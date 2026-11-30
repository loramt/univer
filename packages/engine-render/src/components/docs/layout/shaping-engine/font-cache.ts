/**
 * Copyright 2023-present DreamNum Co., Ltd.
 *
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 *
 *     http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */

import type { Nullable } from '@univerjs/core';
import type {
    IDocumentSkeletonBoundingBox,
    IDocumentSkeletonFontStyle,
} from '../../../../basics/i-document-skeleton-cached';

export const DEFAULT_MEASURE_TEXT = '0';

export interface IMeasureTextCache {
    fontBoundingBoxAscent: number;
    fontBoundingBoxDescent: number;
    actualBoundingBoxAscent: number;
    actualBoundingBoxDescent: number;
    width: number;
}

const getDefaultBaselineOffset = (fontSize: number, scriptSizeRatio = 0.6) => ({
    sbr: scriptSizeRatio,
    sbo: fontSize,
    spr: scriptSizeRatio,
    spo: fontSize,
});

/** The keys of the fonts measured so far: a layout asks for the same few fonts for every glyph. */
const normalFontKeys = new Map<string, string>();

function getNormalFontKey(font: string): string {
    let key = normalFontKeys.get(font);
    if (key === undefined) {
        key = font.replace(/\d+(?:\.\d+)?(?:pt|px)/, '1000pt').trim();
        if (normalFontKeys.size >= 4096) {
            normalFontKeys.clear();
        }
        normalFontKeys.set(font, key);
    }
    return key;
}

/** The line metrics of a face as the page draws it: ascent, descent and line gap in ems, and its size-adjust. */
export interface IFontLineMetrics {
    ascent: number;
    descent: number;
    lineGap: number;
    sizeAdjust?: number;
    /**
     * Where Word draws the underline of the face, as parts of the font size, not of sizeAdjust: its top under the
     * baseline and its thickness (post table: -underlinePosition and underlineThickness).
     */
    underline?: { top: number; thickness: number };
    /**
     * Where Word draws the strikethrough of the face, as parts of the font size: its bottom over the baseline and its
     * thickness (OS/2 table: yStrikeoutPosition - yStrikeoutSize and yStrikeoutSize).
     */
    strikeout?: { bottom: number; thickness: number };
}

/**
 * The line metrics of the face that a family draws the space with in a variant, as the page has them, or undefined
 * when the page has no face of the family.
 */
export type FontLineMetricsResolver = (family: string, bold: boolean, italic: boolean) => IFontLineMetrics | undefined;

/**
 * The single line height of a face at 1000 pt, in pixels, as Word lays it out: its ascent, descent and line gap at the
 * font size, size-adjust applied, summed exactly. Measured in the PDFs of Word of the bench of the Mosaico of Golden
 * Group: rows of a nested table in Arial 10 pt with a border of half a point, 11.99964 pt on 1574 rows (the sum, 11.49902
 * pt, and the border); Queens Park 10 pt, 11.72025 pt on 2666 lines (the sum, 11.72). The height Chrome gives the CSS
 * "normal" line height, each part rounded to the pixel at 1000 pt, is 11.505 and 11.7225: as many rows of the probes of
 * the verifier as add 0.27 pt went to the next page. Never measured in the DOM, which follows the scale of the screen
 * and the zoom of the browser (X1 of the ninth check).
 */
export function getNormalLineHeightAt1000pt(metrics: IFontLineMetrics): number {
    return (4000 / 3) * (metrics.sizeAdjust ?? 1) * (metrics.ascent + metrics.descent + metrics.lineGap);
}

/**
 * The glyphs of a face as its font file has them, in font units: the advances Word lays text out with, the lowest and
 * highest points of the drawings and the pair kerning. The canvas gives other numbers on every system: Chrome on Linux
 * (FreeType) scales the units of a face of 1000 units per em in fixed point, 1.7e-3 px off at 1024 px, where the Mac
 * gives the units of the font, and the Mosaico of Golden Group broke two lines on AWS elsewhere than on the Mac; the
 * drawings it measures at the size of the text are hinted, up to 15.7 px apart at 1024 px.
 */
export interface IFontGlyphMetrics {
    unitsPerEm: number;
    /**
     * A face of another family, which the page draws for a family it has neither a file nor an equivalent of: the text
     * is drawn and measured with it, but the family is not on the page (hasOwnFaces).
     */
    standIn?: boolean;
    /** The scale the page draws the face at, its CSS size-adjust: 1 when it has none. */
    sizeAdjust?: number;
    /** The advance of the glyph of a code point, or undefined when the face has no glyph for it. */
    advance(codePoint: number): number | undefined;
    /** The lowest and the highest point of the drawing of a code point's glyph (yMin, yMax); [0, 0] when it draws nothing. */
    extent(codePoint: number): readonly [number, number] | undefined;
    /** The kerning of the face between two code points it has, in font units (its GPOS kerning, else its kern table). */
    kerning(left: number, right: number): number;
    /**
     * For a face the page measures but draws with another one (the tables of a font of Windows or Office, drawn with the
     * open font that stands in for its family): the advance of the glyph the page draws for a code point, in ems of the
     * font size, or undefined when it draws it with no tables. The glyph is drawn scaled across to this face's advance
     * (getFontFileDrawScale), so that it ends where the next one begins.
     */
    drawnAdvance?(codePoint: number): number | undefined;
}

/**
 * The glyphs of the face a family draws a code point with in a variant, as the page draws it, or undefined when the
 * page has no tables for it: the canvas measures that text then.
 */
export type FontGlyphMetricsResolver = (family: string, bold: boolean, italic: boolean, codePoint: number) => IFontGlyphMetrics | undefined;

/** The advance and the extents of a text from the font files, in ems of the size of its font. */
interface IFontFileTextMetrics {
    advance: number;
    ascent: number;
    descent: number;
}

/** The fonts parsed so far, by their key at 1000 pt. */
const parsedFonts = new Map<string, { bold: boolean; italic: boolean; families: string[] } | undefined>();

/** The variant and the families of a font string, "<style> <weight> <size> <families>" as getFontStyleString writes it. */
function parseFontString(font: string): { bold: boolean; italic: boolean; families: string[] } | undefined {
    if (parsedFonts.has(font)) {
        return parsedFonts.get(font);
    }
    const parsed = parseFontStringUncached(font);
    if (parsedFonts.size >= 4096) {
        parsedFonts.clear();
    }
    parsedFonts.set(font, parsed);
    return parsed;
}

function parseFontStringUncached(font: string): { bold: boolean; italic: boolean; families: string[] } | undefined {
    const match = /^(?:(normal|italic|oblique)\s+)?(?:(normal|bold|bolder|lighter|\d+)\s+)?\d+(?:\.\d+)?(?:pt|px)\s+(.+)$/.exec(font.trim());
    if (!match) {
        return undefined;
    }
    return {
        italic: match[1] === 'italic' || match[1] === 'oblique',
        bold: match[2] === 'bold' || match[2] === 'bolder' || Number(match[2]) >= 600,
        families: splitFontFamilies(match[3]),
    };
}

/** The families of a CSS font list, without their quotes. */
function splitFontFamilies(list: string): string[] {
    return list.split(',').map((family) => family.trim().replace(/^(["'])(.*)\1$/, '$2')).filter(Boolean);
}

interface IFontData {
    notDefWidth: number;
    ascender: number;
    descender: number;
    typoAscender: number;
    typoDescender: number;
    strikeoutPosition: number;
    subscriptSizeRatio: number;
    subscriptOffset: number;
    superscriptSizeRatio: number;
    superscriptOffset: number;
    hdmxData?: number[]; // hdmxData https://docs.microsoft.com/en-us/typography/opentype/spec/recom#hdmx
    glyphHorizonMap: Map<number, IGlyphHorizonData>;
}

interface IGlyphHorizonData {
    width: number;
    lsb: number;
    pixelsPerEm?: number[];
}

/** Invalidates selected CSS font keys in both measurement caches; registered font data is retained. */
export function invalidateDocumentFontMetrics(matches: (fontStyle: string) => boolean): boolean {
    return FontCache.invalidateMetrics(matches);
}

export class FontCache {
    private static _normalLineHeightCache = new Map<string, number>();

    private static _lineMetricsResolver: FontLineMetricsResolver | null = null;

    private static _glyphMetricsResolver: FontGlyphMetricsResolver | null = null;

    /** The metrics of texts from the font files, by font at 1000 pt and text: null when a code point has no tables. */
    private static _fontFileTextCache = new Map<string, Map<string, IFontFileTextMetrics | null>>();

    private static _fontFileDrawScaleCache = new Map<string, Map<string, number | null>>();

    /** The line metrics resolved for each font, by its key at 1000 pt: what a layout Worker, without the page, receives. */
    private static _lineMetricsCache = new Map<string, IFontLineMetrics>();

    /**
     * Gives the font cache the line metrics of the faces of the page, from which it computes their CSS "normal" line
     * height: the descriptors the page gives the faces, or their tables. Measured in the DOM, that height depends on
     * the scale of the screen and on the zoom of the browser. The measures made so far are forgotten.
     */
    static setFontLineMetricsResolver(resolver: FontLineMetricsResolver | null): void {
        this._lineMetricsResolver = resolver;
        this._normalLineHeightCache.clear();
        this._lineMetricsCache.clear();
        this._metricsRevision++;
    }

    /**
     * Gives the font cache the glyphs of the faces of the page from their font files (IFontGlyphMetrics): the text of
     * Word documents is measured with them, the same on every system, and on the canvas only where the page has no
     * tables. A layout Worker, which has no page, measures on its canvas. The measures made so far are forgotten.
     */
    static setFontGlyphMetricsResolver(resolver: FontGlyphMetricsResolver | null): void {
        this._glyphMetricsResolver = resolver;
        this._fontFileTextCache.clear();
        this._fontFileDrawScaleCache.clear();
        this._metricsRevision++;
    }

    /** Forgets the measures from the font files, for a page whose faces gained tables (a subset that arrived). */
    static invalidateFontFileMetrics(): void {
        this._fontFileTextCache.clear();
        this._fontFileDrawScaleCache.clear();
        this._metricsRevision++;
    }

    /**
     * The face the first family of a font draws a code point with, from the page's tables, or undefined: the browser
     * takes the next family of the list only when the first has no face for the character, and with the bundled fonts
     * every family has the fallback faces of the page within it.
     */
    private static _glyphFace(font: { bold: boolean; italic: boolean; families: string[] }, codePoint: number): IFontGlyphMetrics | undefined {
        const resolver = this._glyphMetricsResolver;
        const family = font.families[0];
        if (!resolver || family == null) {
            return undefined;
        }
        const face = resolver(family, font.bold, font.italic, codePoint);
        return face && face.advance(codePoint) != null ? face : undefined;
    }

    /**
     * Whether the page draws every character of a text with faces of a family itself, its file or an equivalent with its
     * widths, from the tables of its faces: false when a character has none, or only those of another family standing in
     * for it; undefined where the layout has no tables (a Worker, which measures and draws on its canvas alike).
     */
    static hasOwnFaces(family: string, bold: boolean, italic: boolean, content: string): boolean | undefined {
        const resolver = this._glyphMetricsResolver;
        if (!resolver || content.length === 0) {
            return undefined;
        }
        for (const character of content) {
            const codePoint = character.codePointAt(0)!;
            const face = resolver(family, bold, italic, codePoint);
            if (!face || face.standIn === true || face.advance(codePoint) == null) {
                return false;
            }
        }
        return true;
    }

    /**
     * The advance and the vertical extents of a text from the font files, in ems of the size of its font (the
     * size-adjust of each face applied), or undefined when one of its code points has no tables.
     */
    static getFontFileTextMetrics(content: string, fontString: string): IFontFileTextMetrics | undefined {
        if (!this._glyphMetricsResolver || content.length === 0) {
            return undefined;
        }
        const key = getNormalFontKey(fontString);
        let byText = this._fontFileTextCache.get(key);
        const cached = byText?.get(content);
        if (cached !== undefined) {
            return cached ?? undefined;
        }
        const font = parseFontString(key);
        let result: IFontFileTextMetrics | null = null;
        if (font) {
            let advance = 0;
            let ascent = 0;
            let descent = 0;
            let complete = true;
            for (const character of content) {
                const codePoint = character.codePointAt(0)!;
                const face = this._glyphFace(font, codePoint);
                if (!face) {
                    complete = false;
                    break;
                }
                const scale = (face.sizeAdjust ?? 1) / face.unitsPerEm;
                advance += face.advance(codePoint)! * scale;
                const [yMin, yMax] = face.extent(codePoint) ?? [0, 0];
                ascent = Math.max(ascent, yMax * scale);
                descent = Math.max(descent, -yMin * scale);
            }
            result = complete ? { advance, ascent, descent } : null;
        }
        if (!byText) {
            if (this._fontFileTextCache.size >= 1024) {
                this._fontFileTextCache.clear();
            }
            byText = new Map();
            this._fontFileTextCache.set(key, byText);
        }
        byText.set(content, result);
        return result ?? undefined;
    }

    /**
     * How much wider than the glyphs the page draws a text is, as the font files measure it: the advance of its faces
     * over that of the faces drawing it (IFontGlyphMetrics.drawnAdvance), or undefined when the faces measuring it draw
     * it themselves or the page has no tables for one of them. A Word document in a font of Windows or Office is laid
     * out with the advances of that font and drawn with an open one: its glyphs are drawn scaled across by this, each
     * as wide as in Word, neither touching the next one nor leaving a gap Word does not leave.
     */
    static getFontFileDrawScale(content: string, fontString: string): number | undefined {
        if (!this._glyphMetricsResolver || content.length === 0) {
            return undefined;
        }
        const key = getNormalFontKey(fontString);
        let byText = this._fontFileDrawScaleCache.get(key);
        const cached = byText?.get(content);
        if (cached !== undefined) {
            return cached ?? undefined;
        }
        const font = parseFontString(key);
        let result: number | null = null;
        if (font) {
            let measured = 0;
            let drawn = 0;
            for (const character of content) {
                const codePoint = character.codePointAt(0)!;
                const face = this._glyphFace(font, codePoint);
                const drawnAdvance = face?.drawnAdvance?.(codePoint);
                if (!face || drawnAdvance == null) {
                    drawn = 0;
                    break;
                }
                measured += face.advance(codePoint)! * (face.sizeAdjust ?? 1) / face.unitsPerEm;
                drawn += drawnAdvance;
            }
            result = drawn > 0 && measured > 0 ? measured / drawn : null;
        }
        if (!byText) {
            if (this._fontFileDrawScaleCache.size >= 1024) {
                this._fontFileDrawScaleCache.clear();
            }
            byText = new Map();
            this._fontFileDrawScaleCache.set(key, byText);
        }
        byText.set(content, result);
        return result ?? undefined;
    }

    /**
     * The width of a text as the layout of a document measures it, in pixels: from the font files in a Word document
     * (fromFontFiles) where the page has them, else on the canvas with `canvasFont`, at the size of the font string.
     */
    static measureTextWidth(
        content: string,
        fontString: string,
        fontSize: number,
        fromFontFiles: boolean,
        canvasFont: string = fontString,
        kerning?: CanvasFontKerning
    ): number {
        const file = fromFontFiles ? this.getFontFileTextMetrics(content, fontString) : undefined;
        return file ? file.advance * (fontSize / 0.75) : this.getMeasureText(content, canvasFont, kerning).width;
    }

    /**
     * The kerning between the last character of a text and the first of the next one from the font files, in ems of
     * the size of their font, or undefined when the page has no tables for them: 0 when they are drawn with different
     * faces, between which the browser does not kern either.
     */
    static getFontFileKerning(left: string, right: string, fontString: string): number | undefined {
        if (!this._glyphMetricsResolver || !left || !right) {
            return undefined;
        }
        const font = parseFontString(getNormalFontKey(fontString));
        const last = [...left].pop()!.codePointAt(0)!;
        const first = right.codePointAt(0)!;
        const leftFace = font && this._glyphFace(font, last);
        const rightFace = font && this._glyphFace(font, first);
        if (!leftFace || !rightFace) {
            return undefined;
        }
        if (leftFace !== rightFace) {
            return 0;
        }
        return leftFace.kerning(last, first) * (leftFace.sizeAdjust ?? 1) / leftFace.unitsPerEm;
    }

    private static _getTextHeightCache: { [key: string]: { width: number; height: number } } = {};

    private static _context: CanvasRenderingContext2D | OffscreenCanvasRenderingContext2D | null;

    private static _fontDataMap: Map<string, IFontData> = new Map();

    private static _globalFontMeasureCache: Map<string, Map<string, IMeasureTextCache>> = new Map();

    private static _metricsRevision = 0;

    static get metricsRevision(): number {
        return this._metricsRevision;
    }

    static get globalFontMeasureCache() {
        return this._globalFontMeasureCache;
    }

    static invalidateMetrics(matches: (fontStyle: string) => boolean): boolean {
        this._metricsRevision++;
        let changed = false;
        const keys = new Set([
            ...this._globalFontMeasureCache.keys(),
            ...Object.keys(this._getTextHeightCache),
            ...this._normalLineHeightCache.keys(),
        ]);
        for (const key of keys) {
            if (matches(key)) {
                this._globalFontMeasureCache.delete(key);
                delete this._getTextHeightCache[key];
                this._normalLineHeightCache.delete(key);
                this._normalLineHeightCache.delete(getNormalFontKey(key));
                this._lineMetricsCache.delete(key);
                this._lineMetricsCache.delete(getNormalFontKey(key));
                changed = true;
            }
        }
        return changed;
    }

    static setFontMeasureCache(fontStyle: string, content: string, tm: IMeasureTextCache) {
        if (!this._globalFontMeasureCache.has(fontStyle)) {
            this._globalFontMeasureCache.set(fontStyle, new Map());
        }

        const fontMeasureCache = this._globalFontMeasureCache.get(fontStyle);
        if (fontMeasureCache) {
            fontMeasureCache.set(content, tm);
        }
    }

    static clearFontMeasureCache(path: string) {
        const pathArr = path.split('/');
        if (pathArr.length === 1) {
            const fontStyle = pathArr[0];
            this._globalFontMeasureCache.delete(fontStyle);
        } else if (pathArr.length === 2) {
            const fontStyle = pathArr[0];
            const content = pathArr[1];
            this._globalFontMeasureCache.get(fontStyle)?.delete(content);
        } else {
            return false;
        }
        this._metricsRevision++;
        return true;
    }

    static getFontMeasureCache(fontStyle: string, content: string): Nullable<IMeasureTextCache> {
        return this._globalFontMeasureCache.get(fontStyle)?.get(content);
    }

    // Automatically clear text cache, threshold is adjustable, clear rule is to delete half of the cache after reaching the upper limit
    static autoCleanFontMeasureCache(cacheLimit: number = 1000000) {
        let allSize = 0;
        let isDelete = false;

        for (const item of this._globalFontMeasureCache) {
            const [, values] = item;
            allSize += values.size;
            if (allSize > cacheLimit) {
                isDelete = true;
                break;
            }
        }

        if (isDelete) {
            let deleteAllSize = 0;
            for (const item of this._globalFontMeasureCache) {
                const [key, values] = item;
                deleteAllSize += values.size;
                if (deleteAllSize > cacheLimit / 2) {
                    const limit = deleteAllSize - cacheLimit / 2;
                    this._clearMeasureCache(limit, values); // If the number of characters under the font style exceeds the threshold, clear deeply internally
                    break;
                }

                // Clear font cache under the entire style
                this._globalFontMeasureCache.delete(key);
            }

            return true;
        }

        return false;
    }

    static getBaselineOffsetInfo(fontFamily: string, fontSize: number, defaultScriptSizeRatio = 0.6) {
        if (this._fontDataMap.size === 0) {
            return getDefaultBaselineOffset(fontSize, defaultScriptSizeRatio);
        }

        const fontFamilyList = fontFamily.split(',');

        for (let ff of fontFamilyList) {
            ff = ff.replace(/'/g, '');
            const fontData = this._fontDataMap.get(ff);
            if (!fontData) {
                continue;
            }

            const { subscriptSizeRatio, subscriptOffset, superscriptSizeRatio, superscriptOffset } = fontData;

            return {
                sbr: subscriptSizeRatio,
                sbo: subscriptOffset * fontSize,
                spr: superscriptSizeRatio,
                spo: superscriptOffset * fontSize,
            };
        }
        return getDefaultBaselineOffset(fontSize, defaultScriptSizeRatio);
    }

    static getTextSizeByDom(text: string, fontStyle: string) {
        if (fontStyle in this._getTextHeightCache) {
            return this._getTextHeightCache[fontStyle];
        }

        if (typeof document === 'undefined') {
            return {
                width: 0,
                height: this._getFontSizeFromStyle(fontStyle),
            };
        }

        let dom = document.getElementById('universheetTextSizeTest');
        const defaultStyle = 'float:left;white-space:nowrap;visibility:hidden;margin:0;padding:0;';
        if (!dom) {
            dom = document.createElement('span');
            // dom.style.cssText = 'visibility:hidden;';
            dom.id = 'universheetTextSizeTest';
            document.getElementsByTagName('body')[0].appendChild(dom);
        }
        dom.style.cssText += `${defaultStyle};${fontStyle}`;
        dom.textContent = text;
        const rect = dom.getBoundingClientRect();
        const result = { width: rect.width, height: rect.height };
        this._getTextHeightCache[fontStyle] = result;

        return result;
    }

    /**
     * CSS normal spacing includes font leading that Canvas bounding boxes omit. It is computed from the line metrics of
     * the face the font draws the space with (setFontLineMetricsResolver), never measured in the DOM, which rounds it
     * to the pixels of the screen: undefined when the page gives no metrics for the font.
     */
    static getNormalLineHeight(fontStyle: IDocumentSkeletonFontStyle): number | undefined {
        const key = getNormalFontKey(fontStyle.fontString);
        let ratio = this._normalLineHeightCache.get(key);
        if (ratio == null) {
            const metrics = this._resolveLineMetrics(key);
            if (metrics) {
                ratio = getNormalLineHeightAt1000pt(metrics) / 1000;
                if (this._normalLineHeightCache.size >= 1024) {
                    this._normalLineHeightCache.clear();
                }
                this._normalLineHeightCache.set(key, ratio);
            }
        }
        return ratio == null ? undefined : ratio * fontStyle.originFontSize;
    }

    /**
     * The line metrics (ascent, descent, line gap, size-adjust) of the face a font string draws its text with, as the
     * page gives them (setFontLineMetricsResolver), or undefined when the page gives none.
     */
    static getLineMetrics(fontString: string): IFontLineMetrics | undefined {
        return this._resolveLineMetrics(getNormalFontKey(fontString));
    }

    /**
     * The line metrics of the first family of the font that the page has, in the font's variant: those the page gives,
     * or, in a layout Worker, those it was given (setFontLineMetricsCache).
     */
    private static _resolveLineMetrics(font: string): IFontLineMetrics | undefined {
        const cached = this._lineMetricsCache.get(font);
        if (cached) {
            return cached;
        }
        const resolved = this._resolveLineMetricsOfPage(font);
        if (resolved) {
            if (this._lineMetricsCache.size >= 1024) {
                this._lineMetricsCache.clear();
            }
            this._lineMetricsCache.set(font, resolved);
        }
        return resolved;
    }

    private static _resolveLineMetricsOfPage(font: string): IFontLineMetrics | undefined {
        const resolver = this._lineMetricsResolver;
        // "<style> <weight> <size> <families>", as getFontStyleString writes it, the style and the weight optional
        const match = resolver && /^(?:(normal|italic|oblique)\s+)?(?:(normal|bold|bolder|lighter|\d+)\s+)?\d+(?:\.\d+)?(?:pt|px)\s+(.+)$/.exec(font);
        if (!resolver || !match) {
            return undefined;
        }
        const italic = match[1] === 'italic' || match[1] === 'oblique';
        const bold = match[2] === 'bold' || match[2] === 'bolder' || Number(match[2]) >= 600;
        for (const family of splitFontFamilies(match[3])) {
            const metrics = resolver(family, bold, italic);
            if (metrics) {
                return metrics;
            }
        }
        return undefined;
    }

    /** Transfers the line metrics of the fonts of the page to the document layout Worker, with their normal spacing. */
    static getFontLineMetricsCache(): Record<string, IFontLineMetrics> {
        return Object.fromEntries(this._lineMetricsCache);
    }

    static setFontLineMetricsCache(metrics: Record<string, IFontLineMetrics>): void {
        for (const [font, value] of Object.entries(metrics)) {
            if (value && [value.ascent, value.descent, value.lineGap].every((part) => Number.isFinite(part))) {
                if (this._lineMetricsCache.size >= 1024 && !this._lineMetricsCache.has(font)) {
                    this._lineMetricsCache.clear();
                }
                this._lineMetricsCache.set(font, value);
            }
        }
    }

    /** Transfers browser-only normal spacing measurements to the document layout Worker. */
    static getNormalLineHeightCache(): Record<string, number> {
        return Object.fromEntries(this._normalLineHeightCache);
    }

    static setNormalLineHeightCache(metrics: Record<string, number>): void {
        for (const [font, ratio] of Object.entries(metrics)) {
            if (Number.isFinite(ratio) && ratio > 0) {
                if (this._normalLineHeightCache.size >= 1024 && !this._normalLineHeightCache.has(font)) {
                    this._normalLineHeightCache.clear();
                }
                this._normalLineHeightCache.set(font, ratio);
            }
        }
    }

    static getTextSize(
        content: string,
        fontStyle: IDocumentSkeletonFontStyle,
        includeNormalFontLeading = false,
        useUnhintedMetrics = includeNormalFontLeading
    ): IDocumentSkeletonBoundingBox {
        const { fontString, fontSize, fontFamily } = fontStyle;

        let bBox = this._getBoundingBoxByFont(fontFamily, fontSize);

        if (!bBox) {
            const measureText = this.getMeasureText(content, fontString, fontStyle.fontKerning);
            bBox = this._calculateBoundingBoxByMeasureText(measureText, fontStyle);
            if (useUnhintedMetrics) {
                // The ascent and the descent of the face as the page gives its line metrics, exact: those of the canvas,
                // rounded to the pixel at 1024 px, made a line of Arial 10 pt 0.005 pt taller than Word's.
                const lineMetrics = this._resolveLineMetrics(getNormalFontKey(fontString));
                // The advances and the drawings of the font files, the same on every system, where the page has them.
                const file = this.getFontFileTextMetrics(content, fontString);
                // Native-size font boxes and bitmap strikes round to device pixels. Print layout
                // needs scalable advances and line metrics; retain native-size ink bounds. Not measured when the line
                // metrics and the font files give everything it would.
                if (!file || !lineMetrics) {
                    const outlineFont = fontString.replace(/\b\d+(?:\.\d+)?(?:pt|px)\b/, '1024px');
                    const outlineMetrics = this.getMeasureText(content, outlineFont, fontStyle.fontKerning);
                    bBox.width = outlineMetrics.width * (fontSize / 0.75) / 1024;
                    const metricScale = (fontStyle.originFontSize / 0.75) / 1024;
                    bBox.ba = outlineMetrics.fontBoundingBoxAscent * metricScale;
                    bBox.bd = outlineMetrics.fontBoundingBoxDescent * metricScale;
                }
                if (lineMetrics) {
                    const size = (fontStyle.originFontSize / 0.75) * (lineMetrics.sizeAdjust ?? 1);
                    bBox.ba = lineMetrics.ascent * size;
                    bBox.bd = lineMetrics.descent * size;
                }
                if (file) {
                    const pixels = fontSize / 0.75;
                    bBox.width = file.advance * pixels;
                    bBox.aba = file.ascent * pixels;
                    bBox.abd = file.descent * pixels;
                }
            }
        }

        return {
            ...bBox,
            normalLineHeight: (includeNormalFontLeading ? this.getNormalLineHeight(fontStyle) : undefined) ?? bBox.ba + bBox.bd,
        };
    }

    /**
     * Measure text on another canvas.
     * @param content
     * @param fontString
     * @returns IMeasureTextCache
     */
    static getMeasureText(content: string, fontString: string, kerning: CanvasFontKerning = 'auto'): IMeasureTextCache {
        if (!this._context) {
            this._context = this._createMeasureContext();
        }
        if (!this._context) {
            return {
                width: 0,
                fontBoundingBoxAscent: 0,
                fontBoundingBoxDescent: 0,
                actualBoundingBoxAscent: 0,
                actualBoundingBoxDescent: 0,
            };
        }
        // const { fontString, fontSize, fontFamily } = fontStyle;

        const ctx = this._context;

        const cacheKey = kerning === 'auto' ? fontString : `${fontString}\u0000${kerning}`;
        const mtc = this.getFontMeasureCache(cacheKey, content);
        if (mtc != null) {
            return mtc;
        }
        ctx.font = fontString;
        if ('fontKerning' in ctx) {
            ctx.fontKerning = kerning;
        }

        const textMetrics = ctx.measureText(content);

        const {
            width,
            fontBoundingBoxAscent,
            fontBoundingBoxDescent,
            actualBoundingBoxAscent,
            actualBoundingBoxDescent,
        } = textMetrics;

        const cache: IMeasureTextCache = {
            width,
            fontBoundingBoxAscent,
            fontBoundingBoxDescent,
            actualBoundingBoxAscent,
            actualBoundingBoxDescent,
        };

        // Compatibility for browsers that do not support textMetrics
        if (
            fontBoundingBoxAscent == null ||
            fontBoundingBoxDescent == null ||
            Number.isNaN(fontBoundingBoxAscent) ||
            Number.isNaN(fontBoundingBoxDescent)
        ) {
            // The height of the ink, from the canvas, which does not depend on the scale of the screen; the DOM, which
            // rounds it to the pixels of the screen, only when the canvas gives none.
            const measuredHeight = actualBoundingBoxAscent + actualBoundingBoxDescent;
            const oneLineTextHeight = Number.isFinite(measuredHeight) && measuredHeight > 0
                ? measuredHeight
                : this.getTextSizeByDom(DEFAULT_MEASURE_TEXT, fontString).height;

            if (ctx.textBaseline === 'top') {
                cache.fontBoundingBoxAscent = cache.actualBoundingBoxAscent = oneLineTextHeight;
                cache.fontBoundingBoxDescent = cache.actualBoundingBoxDescent = 0;
            } else if (ctx.textBaseline === 'middle') {
                cache.fontBoundingBoxDescent = cache.actualBoundingBoxDescent = oneLineTextHeight / 2;
                cache.fontBoundingBoxAscent = cache.actualBoundingBoxAscent = oneLineTextHeight / 2;
            } else {
                cache.fontBoundingBoxDescent = cache.actualBoundingBoxDescent = 0;
                cache.fontBoundingBoxAscent = cache.actualBoundingBoxAscent = oneLineTextHeight;
            }
        }

        this.setFontMeasureCache(cacheKey, content, cache);

        return cache;
    }

    private static _createMeasureContext(): CanvasRenderingContext2D | OffscreenCanvasRenderingContext2D | null {
        if (typeof document !== 'undefined') {
            return document.createElement('canvas').getContext('2d');
        }

        if (typeof OffscreenCanvas !== 'undefined') {
            return new OffscreenCanvas(1, 1).getContext('2d');
        }

        return null;
    }

    private static _getFontSizeFromStyle(fontStyle: string): number {
        const match = /(?:^|\s)(\d+(?:\.\d+)?)px(?:\s|\/|$)/.exec(fontStyle);
        return match == null ? 0 : Number(match[1]);
    }

    private static _clearMeasureCache(limit: number, values: Map<string, IMeasureTextCache>) {
        let valueIndex = 0;
        for (const txtItem of values) {
            const [txtKey] = txtItem;
            if (valueIndex > limit) {
                break;
            }
            values.delete(txtKey);
            valueIndex++;
        }
        return true;
    }

    /**
     * Vertical Metrics https://glyphsapp.com/learn/vertical-metrics
     * @param fontFamily
     * @param fontSize
     * @param content
     * @returns
     */
    private static _getBoundingBoxByFont(fontFamily: string, fontSize = 28, content: string = '') {
        const fontData = this._fontDataMap.get(fontFamily);

        if (!fontData) {
            return;
        }
        const {
            notDefWidth,
            ascender,
            descender,
            typoAscender,
            typoDescender,
            strikeoutPosition,
            subscriptSizeRatio,
            subscriptOffset,
            superscriptSizeRatio,
            superscriptOffset,
            hdmxData,
            glyphHorizonMap,
        } = fontData;

        const pixelsPerEmIndex = hdmxData?.indexOf(Math.floor(fontSize));

        const glyph = glyphHorizonMap.get(content.charCodeAt(0));
        let widthResult = notDefWidth;
        if (glyph) {
            const { width, pixelsPerEm = [] } = glyph;

            if (pixelsPerEmIndex) {
                widthResult = pixelsPerEm[pixelsPerEmIndex];
            } else {
                widthResult = width;
            }
        }
        return {
            width: widthResult * fontSize,
            ba: ascender * fontSize,
            bd: descender * fontSize,
            aba: typoAscender * fontSize,
            abd: typoDescender * fontSize,
            sp: strikeoutPosition * fontSize,
            sbr: subscriptSizeRatio,
            sbo: subscriptOffset * fontSize,
            spr: superscriptSizeRatio,
            spo: superscriptOffset * fontSize,
        };
    }

    private static _calculateBoundingBoxByMeasureText(textCache: IMeasureTextCache, fontStyle: IDocumentSkeletonFontStyle) {
        const {
            width,
            fontBoundingBoxAscent,
            fontBoundingBoxDescent,
            actualBoundingBoxAscent: aba,
            actualBoundingBoxDescent: abd,
        } = textCache;

        const { fontSize, originFontSize } = fontStyle;
        const scale = originFontSize / fontSize;
        const ba = fontBoundingBoxAscent * scale;
        const bd = fontBoundingBoxDescent * scale;

        return {
            width,
            ba,
            bd,
            aba,
            abd,
            sp: (fontBoundingBoxAscent + fontBoundingBoxDescent) / 2,
            sbr: 0.6,
            spr: 0.6,
            // https://en.wikipedia.org/wiki/Subscript_and_superscript Microsoft Word 2015
            sbo: (ba + bd) * 0.141,
            spo: (ba + bd) * 0.4,
        };
    }
}
