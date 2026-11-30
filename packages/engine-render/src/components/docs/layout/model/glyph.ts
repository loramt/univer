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

import { BooleanNumber, BulletAlignment, DataStreamTreeTokenType, DEFAULT_STYLES, GridType } from '@univerjs/core';
import type {
    IAdjustability,
    IDocumentSkeletonBoundingBox,
    IDocumentSkeletonBullet,
    IDocumentSkeletonDivide,
    IDocumentSkeletonFontStyle,
    IDocumentSkeletonGlyph,
} from '../../../../basics/i-document-skeleton-cached';
import type { IFontCreateConfig } from '../../../../basics/interfaces';
import type { IDocumentCompatibilityPolicy } from '../../document-compatibility';
import { cjk } from '../../../../basics/cjk-regexp';
import { GlyphType } from '../../../../basics/i-document-skeleton-cached';
import {
    getFirstGrapheme,
    getTextWithCaps,
    hasArabic,
    isCjkCenterAlignedPunctuation,
    isCjkLeftAlignedPunctuation,
    isCjkRightAlignedPunctuation,
    resolveTextStyleEastAsiaFont,
} from '../../../../basics/tools';
import { getCheckboxShapeSize, isCheckboxGlyph } from '../../../../shape/checkbox';
import {
    applyFontMetricCompatibility,
    getDocumentCompatibilityPolicy,
    getDocumentFontStyle,
    getSmallCapsFontStyle,
    getWordScriptOffsets,
    isTraditionalDocumentCompatibility,
} from '../../document-compatibility';
import { preloadDocumentImage } from '../../extensions/document-image-preload';
import { FontCache } from '../shaping-engine/font-cache';
import { validationGrid } from '../tools';
import { applyTextBorderEdge, getGlyphTextBorder, getTextBorderRoom } from './text-border';

export function isSpace(char: string) {
    const SPACE_CHARS = [' ', '\u{00A0}', '　'];

    return SPACE_CHARS.includes(char);
}

export function getGlyphGroupFontBoundingBox(
    policy: IDocumentCompatibilityPolicy | undefined,
    ...glyphGroups: IDocumentSkeletonGlyph[][]
): { boundingBoxAscent: number; boundingBoxDescent: number; normalLineHeight: number } {
    let boundingBoxAscent = 0;
    let boundingBoxDescent = 0;
    let markAscent = 0;
    let markDescent = 0;
    let normalLineHeight = 0;
    let markNormalLineHeight = 0;
    let leadingAscent = 0;
    let leadingDescent = 0;
    const traditional = isTraditionalDocumentCompatibility(policy);
    let hasInlineObject = false;
    let hasListMarker = false;
    let hasOtherContent = false;
    for (const glyphs of glyphGroups) {
        for (const glyph of glyphs) {
            // Word excludes breakable whitespace from line height, but not NBSP.
            if (traditional && (glyph.content === ' ' || glyph.content === '\t' || glyph.content === '\u3000')) {
                continue;
            }
            const { ba, bd } = glyph.bBox;
            if (glyph.streamType === DataStreamTreeTokenType.PARAGRAPH) {
                markAscent = Math.max(markAscent, ba);
                markDescent = Math.max(markDescent, bd);
                markNormalLineHeight = Math.max(markNormalLineHeight, glyph.bBox.normalLineHeight ?? 0);
                continue;
            }
            // A run with a character border takes the room of its box above and below its text (text-border.ts).
            const borderRoom = traditional ? getTextBorderRoom(getGlyphTextBorder(glyph)) : 0;
            boundingBoxAscent = Math.max(boundingBoxAscent, ba + borderRoom);
            boundingBoxDescent = Math.max(boundingBoxDescent, bd + borderRoom);
            if (traditional && glyph.bBox.lineLeading) {
                leadingAscent = Math.max(leadingAscent, ba + borderRoom + glyph.bBox.lineLeading / 2);
                leadingDescent = Math.max(leadingDescent, bd + borderRoom + glyph.bBox.lineLeading / 2);
            }
            normalLineHeight = Math.max(normalLineHeight, glyph.bBox.normalLineHeight == null ? 0 : glyph.bBox.normalLineHeight + 2 * borderRoom);
            hasListMarker ||= glyph.glyphType === GlyphType.LIST;
            if (glyph.streamType === DataStreamTreeTokenType.CUSTOM_BLOCK && glyph.width > 0) {
                hasInlineObject = true;
            } else if (glyph.width !== 0 || ba !== 0 || bd !== 0) {
                hasOtherContent = true;
            }
        }
    }
    // Word uses the paragraph-end font for empty lines, not to enlarge a line
    // that already contains text or an inline object.
    const ignoreDrawingMLMark = policy?.mode === 'drawingml' && glyphGroups.some((glyphs) => glyphs.some((glyph) =>
        glyph.content && glyph.streamType !== DataStreamTreeTokenType.PARAGRAPH && glyph.glyphType !== GlyphType.LIST
    ));
    if (!ignoreDrawingMLMark && (!traditional || (!hasInlineObject && !hasOtherContent))) {
        boundingBoxAscent = Math.max(boundingBoxAscent, markAscent);
        boundingBoxDescent = Math.max(boundingBoxDescent, markDescent);
        normalLineHeight = Math.max(normalLineHeight, markNormalLineHeight);
    }
    if (traditional && (hasInlineObject || hasListMarker)) {
        boundingBoxAscent = Math.max(boundingBoxAscent, leadingAscent);
        boundingBoxDescent = Math.max(boundingBoxDescent, leadingDescent);
        if (!hasOtherContent) {
            // An object-only line still uses its paragraph font for multiple-line leading.
            normalLineHeight = Math.max(normalLineHeight, markNormalLineHeight);
        }
    }
    return { boundingBoxAscent, boundingBoxDescent, normalLineHeight };
}

export function getTextHorizontalScale(percent?: number): number {
    return percent != null && Number.isFinite(percent) && percent > 0 ? percent / 100 : 1;
}

/**
 * The horizontal scale a glyph is drawn at: the character scale of its run (w:w) and the scale that makes the glyph
 * of the open font drawing it as wide as the face measuring it (fontDrawScale).
 */
export function getGlyphPaintScale(glyph: IDocumentSkeletonGlyph): number {
    return getTextHorizontalScale(glyph.ts?.sa) * (glyph.fontDrawScale ?? 1);
}
// Whether the glyph is justifiable.
export function isJustifiable(
    content: string
) {
    // punctuation style is not relevant here.
    return isSpace(content)
        || cjk.hasCJKText(content)
        || isCjkLeftAlignedPunctuation(content)
        || isCjkRightAlignedPunctuation(content)
        || isCjkCenterAlignedPunctuation(content);
}

export function baseAdjustability(content: string, width: number, emWidth = width): IAdjustability {
    // CJK punctuation compression removes side spacing, not the half-em glyph itself.
    // Proportional fonts may already provide half-width punctuation with no spacing to remove.
    const punctuationSpacing = Math.min(width / 2, Math.max(0, width - emWidth / 2));
    if (isSpace(content)) {
        return {
            // The number for spaces is from Knuth-Plass' paper
            stretchability: [0, width / 2.0],
            shrinkability: [0, width / 3.0],
        };
    } else if (isCjkLeftAlignedPunctuation(content)) {
        return {
            stretchability: [0, 0],
            shrinkability: [0, punctuationSpacing],
        };
    } else if (isCjkRightAlignedPunctuation(content)) {
        return {
            stretchability: [0, 0],
            shrinkability: [punctuationSpacing, 0],
        };
    } else if (isCjkCenterAlignedPunctuation(content)) {
        return {
            stretchability: [0, 0],
            shrinkability: [punctuationSpacing / 2, punctuationSpacing / 2],
        };
    } else {
        return {
            stretchability: [0, 0],
            shrinkability: [0, 0],
        };
    }
}

/**
 * A curly quote of East Asian text, in a pair of punctuation: one the run draws with its East Asian font
 * (w:hint="eastAsia"), or one beside East Asian punctuation. Word compresses such pairs as East Asian punctuation,
 * but not the quotes of Latin text: in the probe larghezze of the bench its groups "’’’’’’" keep the advance of the
 * font (VC of the twelfth check).
 */
function isEastAsianQuote(glyph: IDocumentSkeletonGlyph, other: IDocumentSkeletonGlyph): boolean {
    return /^[“”‘’]$/.test(glyph.content) && (cjk.hasCJKPunctuation(other.content) || glyph.eastAsianFont === true);
}

export function adjustAdjacentPunctuationSpacing(glyphs: IDocumentSkeletonGlyph[], includeEastAsianQuotes = false): boolean {
    let changed = false;
    for (let index = 0; index < glyphs.length - 1; index++) {
        const current = glyphs[index];
        const next = glyphs[index + 1];
        const delta = current.width / 2;
        if (
            (cjk.hasCJKPunctuation(current.content) || (includeEastAsianQuotes && isEastAsianQuote(current, next))) &&
            (cjk.hasCJKPunctuation(next.content) || (includeEastAsianQuotes && isEastAsianQuote(next, current))) &&
            current.ts?.textAdvance === undefined && next.ts?.textAdvance === undefined &&
            delta > 0 && current.adjustability.shrinkability[1] + next.adjustability.shrinkability[0] >= delta
        ) {
            const right = Math.min(current.adjustability.shrinkability[1], delta);
            glyphShrinkRight(current, right);
            glyphShrinkLeft(next, delta - right);
            changed = true;
        }
    }
    return changed;
}

export function getGlyphGroupStretchability(glyphGroup: IDocumentSkeletonGlyph[]): number {
    let stretchability = 0;
    for (const glyph of glyphGroup) {
        const [left, right] = glyph.adjustability.stretchability;
        stretchability += left + right;
    }
    return stretchability;
}

export function getGlyphGroupShrinkability(glyphGroup: IDocumentSkeletonGlyph[], punctuationOnly = false): number {
    let shrinkability = 0;
    for (const glyph of glyphGroup) {
        if (punctuationOnly
            && !isCjkLeftAlignedPunctuation(glyph.content)
            && !isCjkRightAlignedPunctuation(glyph.content)
            && !isCjkCenterAlignedPunctuation(glyph.content)) {
            continue;
        }
        const [left, right] = glyph.adjustability.shrinkability;
        shrinkability += left + right;
    }
    return shrinkability;
}

export function createSkeletonWordGlyph(
    content: string,
    config: IFontCreateConfig,
    glyphWidth?: number
): IDocumentSkeletonGlyph {
    return _createSkeletonWordOrLetter(GlyphType.WORD, content, config, glyphWidth);
}

export function createSkeletonLetterGlyph(
    content: string,
    config: IFontCreateConfig,
    glyphMetrics?: number | { ascent?: number; descent?: number; width?: number }
): IDocumentSkeletonGlyph {
    const glyphWidth = typeof glyphMetrics === 'number' ? glyphMetrics : glyphMetrics?.width;
    const glyph = _createSkeletonWordOrLetter(GlyphType.LETTER, content, config, glyphWidth);

    if (typeof glyphMetrics === 'object' && config.textStyle.hidden !== true) {
        if (glyphMetrics.ascent != null) {
            glyph.bBox.ba = glyph.bBox.aba = glyphMetrics.ascent;
            delete glyph.bBox.fontAscent;
        }
        if (glyphMetrics.descent != null) {
            glyph.bBox.bd = glyph.bBox.abd = glyphMetrics.descent;
            delete glyph.bBox.fontDescent;
        }
    }

    return glyph;
}

const WHOLE_ENTITY_RENDER_MARKER = '\u200B';

/**
 * Creates one non-text skeleton glyph for a whole entity whose source spans
 * multiple model characters. `raw` and `count` retain the source mapping.
 *
 * The zero-width marker keeps the glyph in the document paint loop so a
 * component extension can render the entity, without painting its model
 * source as ordinary text.
 */
export function createSkeletonWholeEntityGlyph(
    raw: string,
    config: IFontCreateConfig,
    glyphMetrics: { ascent?: number; descent?: number; width?: number }
): IDocumentSkeletonGlyph {
    const glyph = createSkeletonLetterGlyph(raw, config, glyphMetrics);

    if (config.textStyle.hidden === true) {
        return glyph;
    }

    glyph.adjustability = baseAdjustability(WHOLE_ENTITY_RENDER_MARKER, glyph.width);
    glyph.bBox.width = glyph.width;
    glyph.content = WHOLE_ENTITY_RENDER_MARKER;
    glyph.count = raw.length;
    glyph.glyphType = GlyphType.PLACEHOLDER;
    glyph.isJustifiable = false;
    glyph.raw = raw;
    glyph.streamType = DataStreamTreeTokenType.LETTER;

    return glyph;
}

export function createSkeletonTabGlyph(config: IFontCreateConfig, glyphWidth?: number): IDocumentSkeletonGlyph {
    return _createSkeletonWordOrLetter(GlyphType.TAB, DataStreamTreeTokenType.TAB, config, glyphWidth);
}

export function createHyphenDashGlyph(config: IFontCreateConfig) {
    const dashLetterGlyph = _createSkeletonWordOrLetter(GlyphType.LETTER, '-', config);
    dashLetterGlyph.count = 0;

    return dashLetterGlyph;
}

// It is used to create inline custom blocks, such as inline images, to occupy placeholders in the layout.
export function createSkeletonCustomBlockGlyph(config: IFontCreateConfig, glyphWidth = 0, glyphHeight = 0, drawingId = ''): IDocumentSkeletonGlyph {
    const { fontStyle, textStyle } = config;
    const content = DataStreamTreeTokenType.CUSTOM_BLOCK;

    return {
        content: '',
        raw: content,
        ts: textStyle,
        fontStyle,
        width: glyphWidth,
        bBox: {
            width: 0,
            ba: glyphHeight, // Or 1/2 glyphHeight each for ba and bd.
            bd: 0,
            aba: 0,
            abd: 0,
            sp: 0,
            sbr: 0,
            sbo: 0,
            spr: 0,
            spo: 0,
        },
        xOffset: 0,
        left: 0,
        isJustifiable: false,
        adjustability: baseAdjustability(content, 0),
        glyphType: GlyphType.PLACEHOLDER,
        streamType: content as DataStreamTreeTokenType,
        count: 1,
        drawingId,
    };
}

export function getPairKerningAdjustment(left: string, right: string, font: IDocumentSkeletonFontStyle): number {
    if (font.fontKerning !== 'normal' || !left || !right || /[\u0000-\u001F\u2028\u2029]/u.test(left + right)) {
        return 0;
    }
    // The kerning of the font files (w:kern of Word documents), the same on every system, where the page has them;
    // other documents kern on the canvas, as before the tables.
    const fromFiles = font.fontFileMetrics === true ? FontCache.getFontFileKerning(left, right, font.fontString) : undefined;
    if (fromFiles !== undefined) {
        return fromFiles * (font.fontSize / 0.75);
    }
    // Subtract unkerned shaping to isolate kerning from ligatures and script shaping.
    const adjustment = (text: string) => FontCache.getMeasureText(text, font.fontString, 'normal').width -
        FontCache.getMeasureText(text, font.fontString, 'none').width;
    return adjustment(left + right) - adjustment(left) - adjustment(right);
}

export function applyGlyphKerning(glyphs: IDocumentSkeletonGlyph[]): void {
    for (const glyph of glyphs) {
        if (glyph.kerningAdjustment) {
            glyph.width -= glyph.kerningAdjustment;
            glyph.kerningAdjustment = 0;
        }
    }
    for (let i = 1; i < glyphs.length; i++) {
        const left = glyphs[i - 1];
        const right = glyphs[i];
        const adjustment = getGlyphPairKerningAdjustment(left, right);
        if (adjustment) {
            left.kerningAdjustment = adjustment;
            left.width += adjustment;
        }
    }
}

export function getGlyphPairKerningAdjustment(left?: IDocumentSkeletonGlyph, right?: IDocumentSkeletonGlyph): number {
    const font = left?.fontStyle;
    if (!left || !right || !font || font.fontKerning !== 'normal' || right.fontStyle?.fontKerning !== 'normal' ||
        font.fontString !== right.fontStyle.fontString ||
        left.glyphType !== GlyphType.LETTER || right.glyphType !== GlyphType.LETTER ||
        left.streamType !== DataStreamTreeTokenType.LETTER || right.streamType !== DataStreamTreeTokenType.LETTER ||
        getTextWithCaps(left.raw, left.ts?.caps || left.ts?.smallCaps) !== left.content ||
        getTextWithCaps(right.raw, right.ts?.caps || right.ts?.smallCaps) !== right.content ||
        left.xOffset !== 0 || right.xOffset !== 0 ||
        left.kerningAdjustment == null || right.kerningAdjustment == null ||
        getTextHorizontalScale(left.ts?.sa) !== getTextHorizontalScale(right.ts?.sa)) {
        return 0;
    }
    const adjustment = getPairKerningAdjustment(left.content, right.content, font) * getTextHorizontalScale(left.ts?.sa);
    return Number.isFinite(adjustment) && left.width - left.kerningAdjustment + adjustment >= 0 ? adjustment : 0;
}

/** Shared by skeleton layout and lightweight host measurement; offsets also drive painting. */
export function measureTextWithCharacterSpacing(
    content: string,
    spacing: number | undefined,
    measure: (text: string) => number,
    pairAdjustment?: (left: string, right: string) => number
): { content: string; width: number; inkWidth: number; segments: Array<{ content: string; left: number }> } | undefined {
    if (!spacing || !Number.isFinite(spacing) || !content) {
        return;
    }

    const segments: Array<{ content: string; left: number }> = [];
    let width = 0;
    let inkWidth = 0;
    let index = 0;
    while (index < content.length) {
        let text = getFirstGrapheme(content.slice(index))!;
        index += text.length;
        // Keep cursive joins intact. Canvas cannot insert tracking inside an Arabic word without reshaping it.
        if (hasArabic(text)) {
            while (index < content.length) {
                const next = getFirstGrapheme(content.slice(index))!;
                if (!hasArabic(next)) {
                    break;
                }
                text += next;
                index += next.length;
            }
        }
        const measuredWidth = measure(text);
        const previous = segments[segments.length - 1];
        if (previous && pairAdjustment) {
            width += pairAdjustment(previous.content, text);
        }
        segments.push({ content: text, left: width });
        inkWidth = Math.max(inkWidth, width + measuredWidth);
        // Structural and zero-width formatting characters do not reserve a tracking interval.
        const extra = /^[\u0000-\u001F\u200B-\u200F\u202A-\u202E\u2060-\u206F\uFEFF]+$/u.test(text) ? 0 : spacing;
        width += Math.max(0, measuredWidth + extra);
    }
    return { content, width, inkWidth, segments };
}

/** The characters every script shares that a run with w:hint="eastAsia" draws with its East Asian font in Word. */
const EAST_ASIAN_HINT_CHARACTERS = /^[\u00A1\u00A4\u00A7\u00A8\u00AA\u00AD\u00AF-\u00B4\u00B6-\u00BA\u00BC-\u00BF\u00D7\u00F7\u02B0-\u03CF\u0400-\u04FF\u2000-\u27BF\u2E80-\u2EFF\uE000-\uF8FF\uFB00-\uFB1C]+$/;

/**
 * The East Asian font a text of a run is drawn with: for CJK text, and in a run with w:hint="eastAsia" for the characters
 * every script shares, the run's East Asian font, or its theme's. Undefined for any other text, and for the shared
 * characters where the page has no face of that font for them, or only the face of another font standing in for it:
 * the PDF draws them with the run's own font, and so they are measured and spaced, the same on every system (VC3 of the
 * seventeenth check: without the font, they were measured with the system's sans-serif that came next in the font
 * list, drawn with the run's Latin font, and overlapped; with a stand-in, its narrow quotes closed up as East Asian
 * punctuation over each other).
 */
export function resolveEastAsianFontFamily(
    content: string,
    config: Pick<IFontCreateConfig, 'textStyle' | 'eastAsiaFontScheme'>
): string | undefined {
    const { textStyle } = config;
    const hinted = !cjk.hasCJK(content) && textStyle.fontHint === 'eastAsia' && EAST_ASIAN_HINT_CHARACTERS.test(content);
    if (!hinted && !cjk.hasCJK(content)) {
        return undefined;
    }
    const fallback = config.eastAsiaFontScheme
        ? resolveTextStyleEastAsiaFont({
            ...textStyle,
            eastAsiaFontTheme: textStyle.eastAsiaFontTheme ?? 'minor',
        }, config.eastAsiaFontScheme, content).eastAsiaFontFamily
        : undefined;
    const family = [textStyle.eastAsiaFontFamily?.trim(), fallback !== textStyle.eastAsiaFontFamily ? fallback : undefined]
        .filter(Boolean)
        .join(', ');
    if (!family) {
        return undefined;
    }
    if (hinted) {
        const first = family.split(',')[0].trim().replace(/^['"]|['"]$/g, '');
        if (FontCache.hasOwnFaces(first, textStyle.bl === BooleanNumber.TRUE, textStyle.it === BooleanNumber.TRUE, content) === false) {
            return undefined;
        }
    }
    return family;
}

/**
 * Whether a text is East Asian for the spacing of its run: CJK text, and the characters every script shares in a run
 * with w:hint="eastAsia" where the page draws them with its East Asian font (resolveEastAsianFontFamily).
 */
export function isEastAsianFontCharacter(content: string, config: Pick<IFontCreateConfig, 'textStyle' | 'eastAsiaFontScheme'>): boolean {
    return cjk.hasCJK(content) || resolveEastAsianFontFamily(content, config) != null;
}

export function _createSkeletonWordOrLetter(
    glyphType: GlyphType,
    raw: string,
    config: IFontCreateConfig,
    glyphWidth?: number
): IDocumentSkeletonGlyph {
    const { textStyle, charSpace = 1, gridType = GridType.LINES, snapToGrid = BooleanNumber.FALSE } = config;
    const documentCompatibilityPolicy = config.documentCompatibilityPolicy ?? getDocumentCompatibilityPolicy();
    const content = getTextWithCaps(raw, textStyle.caps || textStyle.smallCaps);
    const eastAsiaFontFamily = resolveEastAsianFontFamily(content, config);
    // A fallback font can paint CJK glyphs while Canvas still reports the Latin font's line metrics.
    // Word uses the East Asian font for ambiguous punctuation/symbols only when the run requests it.
    // Language/charset-dependent Latin extensions are not covered by the font-type hint alone.
    const baseFontStyle = eastAsiaFontFamily
        ? getDocumentFontStyle({ ...textStyle, ff: `${eastAsiaFontFamily}, ${config.fontStyle.fontFamily}` }, undefined, undefined, documentCompatibilityPolicy)
        : config.fontStyle;

    const fontStyle = getSmallCapsFontStyle(raw, textStyle, baseFontStyle, documentCompatibilityPolicy);
    const skipWidthList: string[] = [
        DataStreamTreeTokenType.SECTION_BREAK,
        DataStreamTreeTokenType.TABLE_START,
        DataStreamTreeTokenType.TABLE_END,
        DataStreamTreeTokenType.TABLE_ROW_START,
        DataStreamTreeTokenType.TABLE_ROW_END,
        DataStreamTreeTokenType.TABLE_CELL_START,
        DataStreamTreeTokenType.TABLE_CELL_END,
        DataStreamTreeTokenType.COLUMN_GROUP_START,
        DataStreamTreeTokenType.COLUMN_START,
        DataStreamTreeTokenType.COLUMN_END,
        DataStreamTreeTokenType.COLUMN_GROUP_END,
        DataStreamTreeTokenType.BLOCK_START,
        DataStreamTreeTokenType.BLOCK_END,
        DataStreamTreeTokenType.CUSTOM_RANGE_START,
        DataStreamTreeTokenType.CUSTOM_RANGE_END,
        DataStreamTreeTokenType.COLUMN_BREAK,
        DataStreamTreeTokenType.PAGE_BREAK,
        DataStreamTreeTokenType.DOCS_END,
        DataStreamTreeTokenType.CUSTOM_BLOCK,
    ];
    let streamType = DataStreamTreeTokenType.LETTER;

    if (skipWidthList.indexOf(content) > -1 || textStyle.hidden === true) {
        const zeroWidthStreamType = skipWidthList.includes(content) || content === DataStreamTreeTokenType.PARAGRAPH
            ? content as DataStreamTreeTokenType
            : DataStreamTreeTokenType.LETTER;
        return {
            content: '',
            raw,
            ts: textStyle,
            fontStyle,
            width: 0,
            bBox: {
                width: 0,
                ba: 0,
                bd: 0,
                aba: 0,
                abd: 0,
                sp: 0,
                sbr: 0,
                sbo: 0,
                spr: 0,
                spo: 0,
            },
            xOffset: 0,
            left: 0,
            isJustifiable: false,
            adjustability: baseAdjustability(content, 0),
            glyphType: GlyphType.PLACEHOLDER,
            streamType: zeroWidthStreamType,
            count: raw.length,
        };
    }

    if (content === DataStreamTreeTokenType.PARAGRAPH) {
        streamType = DataStreamTreeTokenType.PARAGRAPH;
    }

    let bBox = null;
    let xOffset = 0;

    const isDrawingMLLineSeparator = glyphWidth == null && content === '\u2028' && documentCompatibilityPolicy.mode === 'drawingml';
    bBox = FontCache.getTextSize(content, fontStyle, isTraditionalDocumentCompatibility(documentCompatibilityPolicy));
    if (fontStyle !== baseFontStyle) {
        bBox = {
            ...FontCache.getTextSize(content, baseFontStyle, isTraditionalDocumentCompatibility(documentCompatibilityPolicy)),
            width: bBox.width,
            aba: bBox.aba,
            abd: bBox.abd,
        };
    }
    bBox = applyFontMetricCompatibility(
        content,
        fontStyle,
        bBox,
        documentCompatibilityPolicy
    );
    // Word moves the scripts of a Word document by half points from the metrics of the face (getWordScriptOffsets).
    const wordLineMetrics = isTraditionalDocumentCompatibility(documentCompatibilityPolicy) ? FontCache.getLineMetrics(fontStyle.fontString) : undefined;
    const wordScriptOffsets = getWordScriptOffsets(textStyle, fontStyle, documentCompatibilityPolicy, wordLineMetrics);
    if (wordScriptOffsets) {
        bBox = { ...bBox, spo: wordScriptOffsets.superscript, sbo: wordScriptOffsets.subscript };
    }
    // Word draws the underline and the strikethrough of a face from its post and OS/2 tables at the size of its text
    // (probe sottolineature-facce of the bench, twelve faces at ten sizes; SL1 and BA1 of the pixel review of the
    // Mosaico: Queens Park 10 pt, underline 0.75 pt under the baseline and 0.5 thick, where it was 2.8 and 0.75)
    const fontPixels = fontStyle.fontSize / 0.75;
    if (wordLineMetrics?.underline) {
        bBox = {
            ...bBox,
            ulTop: wordLineMetrics.underline.top * fontPixels,
            ulThickness: wordLineMetrics.underline.thickness * fontPixels,
        };
    }
    if (wordLineMetrics?.strikeout) {
        bBox = {
            ...bBox,
            stBottom: wordLineMetrics.strikeout.bottom * fontPixels,
            stThickness: wordLineMetrics.strikeout.thickness * fontPixels,
        };
    }
    // Canvas normalizes a line separator to a space; DrawingML breaks must not consume line width.
    if (isDrawingMLLineSeparator ||
        (content === DataStreamTreeTokenType.PARAGRAPH && isTraditionalDocumentCompatibility(documentCompatibilityPolicy))) {
        bBox = { ...bBox, width: 0 };
    }
    if (content === ' ' && config.balanceSpaceWidth
        && config.balanceSingleByteDoubleByteWidth === BooleanNumber.TRUE
        && isTraditionalDocumentCompatibility(documentCompatibilityPolicy)) {
        // Word's compatibility option also expands leading/trailing and consecutive spaces in Latin text.
        bBox = { ...bBox, width: fontStyle.fontSize / 0.75 / 2 };
    }

    const horizontalScale = glyphType === GlyphType.TAB ? 1 : getTextHorizontalScale(textStyle.sa);
    if (horizontalScale !== 1) {
        bBox = { ...bBox, width: bBox.width * horizontalScale };
    }
    const unspacedWidth = bBox.width;
    const spacing = glyphWidth == null && !isDrawingMLLineSeparator && streamType === DataStreamTreeTokenType.LETTER && glyphType !== GlyphType.TAB
        ? measureTextWithCharacterSpacing(
            content,
            textStyle.sc == null ? undefined : textStyle.sc / 0.75,
            (text) => text === content
                ? unspacedWidth
                : applyFontMetricCompatibility(text, fontStyle, FontCache.getTextSize(text, fontStyle, isTraditionalDocumentCompatibility(documentCompatibilityPolicy)), documentCompatibilityPolicy).width * horizontalScale,
            (left, right) => getPairKerningAdjustment(left, right, fontStyle) * horizontalScale
        )
        : undefined;
    if (spacing) {
        bBox = { ...bBox, width: spacing.inkWidth };
    }
    const requestedLineAscent = textStyle.lineAscent;
    const requestedLineDescent = textStyle.lineDescent;
    if (
        typeof requestedLineAscent === 'number'
        && Number.isFinite(requestedLineAscent)
        && requestedLineAscent >= 0
        && typeof requestedLineDescent === 'number'
        && Number.isFinite(requestedLineDescent)
        && requestedLineDescent >= 0
    ) {
        bBox = {
            ...bBox,
            fontAscent: bBox.ba,
            fontDescent: bBox.bd,
            ba: requestedLineAscent,
            bd: requestedLineDescent,
            normalLineHeight: requestedLineAscent + requestedLineDescent,
            lineLeading: 0,
        };
    }
    const { width: contentWidth = 0 } = bBox;
    let width = glyphWidth == null ? spacing?.width ?? contentWidth : glyphWidth * horizontalScale;

    if (!isDrawingMLLineSeparator && validationGrid(gridType, snapToGrid)) {
        // When text also needs to align to the grid, process it
        // const multiple = Math.ceil(contentWidth / charSpace);
        width = (spacing?.width ?? contentWidth) + (cjk.hasCJK(content) ? charSpace : charSpace / 2);
        if (gridType === GridType.SNAP_TO_CHARS) {
            xOffset = (width - contentWidth) / 2;
        }
    }
    const requestedTextAdvance = textStyle.textAdvance;
    const hasFixedTextAdvance = typeof requestedTextAdvance === 'number'
        && Number.isFinite(requestedTextAdvance)
        && requestedTextAdvance >= 0
        && streamType !== DataStreamTreeTokenType.PARAGRAPH;
    if (hasFixedTextAdvance) {
        width = requestedTextAdvance * Array.from(content).length;
    }

    if (content === DataStreamTreeTokenType.PARAGRAPH && isTraditionalDocumentCompatibility(documentCompatibilityPolicy)) {
        // The end mark retains its font height, but occupies no grid cell in Word.
        width = 0;
        xOffset = 0;
    }

    if (config.stackedText) {
        // Layout runs along the future vertical axis; keep the ink width for upright painting.
        // Zero-width glyphs must not reserve a vertical slot.
        width = streamType === DataStreamTreeTokenType.PARAGRAPH || contentWidth === 0
            ? 0
            : bBox.ba + bBox.bd;
        xOffset = 0;
        if (contentWidth > bBox.ba + bBox.bd) {
            bBox.ba = contentWidth / 2;
            bBox.bd = contentWidth / 2;
        }
    }

    // A Word document laid out with the tables of a font of Windows or Office and drawn with an open font: the glyph is
    // drawn as wide as Word's (FontCache.getFontFileDrawScale)
    const fontDrawScale = fontStyle.fontFileMetrics === true && streamType === DataStreamTreeTokenType.LETTER &&
        glyphType !== GlyphType.TAB && !config.stackedText
        ? FontCache.getFontFileDrawScale(content, fontStyle.fontString)
        : undefined;

    const adjustability = hasFixedTextAdvance || config.stackedText
        ? {
            stretchability: [0, 0] as [number, number],
            shrinkability: [0, 0] as [number, number],
        }
        : baseAdjustability(content, width, documentCompatibilityPolicy.mode === 'drawingml' && glyphWidth == null
            ? fontStyle.fontSize * (96 / 72)
            : width);

    return {
        content,
        ts: textStyle,
        fontStyle,
        width,
        bBox,
        xOffset,
        left: 0,
        glyphType,
        streamType,
        isJustifiable: isJustifiable(content),
        adjustability,
        count: raw.length,
        raw,
        ...(!config.stackedText && !hasFixedTextAdvance && glyphWidth == null && !validationGrid(gridType, snapToGrid) && fontStyle.fontKerning === 'normal'
            ? { kerningAdjustment: 0 }
            : {}),
        ...(spacing && spacing.segments.length > 1 ? { textSpacing: spacing } : {}),
        ...(eastAsiaFontFamily ? { eastAsianFont: true } : {}),
        ...(fontDrawScale != null && Math.abs(fontDrawScale - 1) > 1e-6 ? { fontDrawScale } : {}),
    };
}

export function createSkeletonBulletGlyph(
    glyph: IDocumentSkeletonGlyph,
    bulletSkeleton: IDocumentSkeletonBullet,
    charSpaceApply: number,
    documentCompatibilityPolicy?: IDocumentCompatibilityPolicy
): IDocumentSkeletonGlyph {
    const {
        symbol: content,
        ts: bulletTextStyle,
        bulletAlign = BulletAlignment.START,
        bulletType = false,
        imageSource,
        imageSize,
    } = bulletSkeleton;
    const textStyle = {
        ...glyph.ts,
        ...bulletTextStyle,
        st: {
            s: BooleanNumber.FALSE,
        },
    };
    const fontStyle = getDocumentFontStyle(textStyle, undefined, undefined, documentCompatibilityPolicy);
    const metrics = applyFontMetricCompatibility(
        content,
        fontStyle,
        FontCache.getTextSize(content, fontStyle, isTraditionalDocumentCompatibility(documentCompatibilityPolicy)),
        documentCompatibilityPolicy ?? getDocumentCompatibilityPolicy()
    );
    const measuredBoundingBox = { ...metrics, width: metrics.width * getTextHorizontalScale(textStyle.sa) };
    const checkboxSize = bulletSkeleton.checkbox && isCheckboxGlyph(content) ? getCheckboxShapeSize(textStyle.fs) : null;
    // A picture bullet of Word stands on the baseline, as high as the bullet's font size less 2 pt, as wide as its
    // picture's ratio makes it, whatever the size of the shape in the file (Word 365, probe pallini-immagine of the
    // bench: squares of 6.0, 8.05, 9.95, 14.05 and 22 pt at 8, 10, 12, 16 and 24 pt, and pictures twice as wide as
    // high twice as wide; the Mosaico of Golden Group, pages 349 and 350: 8.04 pt square at 10 pt), and at least half a
    // point high. The line takes it as it takes a character of the bullet: only where it is higher than the text.
    const picture = imageSource != null && imageSize != null && isTraditionalDocumentCompatibility(documentCompatibilityPolicy)
        ? (() => {
            const height = Math.max(0.5, (textStyle.fs ?? DEFAULT_STYLES.fs) - 2) * 4 / 3;
            return { source: imageSource, width: height * imageSize.width / imageSize.height, height };
        })()
        : undefined;
    if (picture != null) {
        preloadDocumentImage(picture.source);
    }
    // An empty number of a Word list (a level whose text is empty) draws nothing and has no height of its own: its line
    // is as high as its text (sonda autospaziatura of the bench: the items 11.76 pt apart in Word, as their lines of text
    // are, and 12.84 pt with a bullet of Symbol).
    const emptyNumber = content === '' && picture == null && isTraditionalDocumentCompatibility(documentCompatibilityPolicy);
    const boundingBox = picture != null
        ? { ...measuredBoundingBox, width: picture.width, ba: picture.height, bd: 0, aba: picture.height, abd: 0, lineLeading: 0 }
        : emptyNumber
            ? { ...measuredBoundingBox, width: 0, ba: 0, bd: 0, aba: 0, abd: 0 }
            : checkboxSize == null
                ? measuredBoundingBox
                : _getCheckboxBoundingBox(measuredBoundingBox, checkboxSize);
    const contentWidth = boundingBox.width;
    // When text also needs to align to the grid, process it. LINES default reference is the global font size of the doc

    const multiple = Math.ceil(contentWidth / charSpaceApply);
    // DrawingML uses paragraph indents for bullet spacing, not Word's default tab reservation.
    let width = documentCompatibilityPolicy?.mode === 'drawingml'
        ? contentWidth
        : Math.max(2, multiple) * charSpaceApply;

    let left = 0;

    if (bulletType) {
        // Ordered list processing, left=0 when left-aligned, otherwise adjusted based on contentWidth
        if (bulletAlign === BulletAlignment.CENTER) {
            left = -contentWidth / 2;
            width -= left;
        } else if (bulletAlign === BulletAlignment.END) {
            left = -contentWidth;
            width -= left;
        }
    }

    // The marker can inherit a taller line box, but its ink width must not become the text's width.
    const bBox = checkboxSize == null ? { ..._getMaxBoundingBox(glyph, boundingBox), width: contentWidth } : boundingBox;

    return {
        content,
        ts: textStyle,
        fontStyle,
        width,
        // Line adjustment recomputes advances; keep Word marker alignment as an ink offset.
        xOffset: isTraditionalDocumentCompatibility(documentCompatibilityPolicy) ? left : 0,
        bBox,
        left: isTraditionalDocumentCompatibility(documentCompatibilityPolicy) ? 0 : left,
        isJustifiable: isJustifiable(content),
        adjustability: baseAdjustability(content, width),
        glyphType: GlyphType.LIST,
        streamType: DataStreamTreeTokenType.LETTER,
        ...(checkboxSize == null ? {} : { checkbox: true }),
        ...(picture == null ? {} : { picture }),
        // Deliberately set to 0 so that there is no need to count when calculating the cursor.
        count: 0,
        raw: content,
    };
}

function _getCheckboxBoundingBox(
    boundingBox: IDocumentSkeletonBoundingBox,
    size: number
): IDocumentSkeletonBoundingBox {
    const fontExtra = size - Math.abs(boundingBox.ba) - Math.abs(boundingBox.bd);
    const actualExtra = size - Math.abs(boundingBox.aba) - Math.abs(boundingBox.abd);

    // Expand equally above and below the measured glyph so its font-relative center stays stable.
    return {
        ...boundingBox,
        width: size,
        ba: Math.abs(boundingBox.ba) + fontExtra / 2,
        bd: Math.abs(boundingBox.bd) + fontExtra / 2,
        aba: Math.abs(boundingBox.aba) + actualExtra / 2,
        abd: Math.abs(boundingBox.abd) + actualExtra / 2,
    };
}

// Set the left value of the current glyph based on the width of pre glyph and the left value of the previous glyph.
export function setGlyphGroupLeft(glyphGroup: IDocumentSkeletonGlyph[], left: number = 0) {
    const spanGroupLen = glyphGroup.length;
    let preGlyph;

    for (let i = 0; i < spanGroupLen; i++) {
        const glyph = glyphGroup[i];
        glyph.left = preGlyph ? preGlyph.left + preGlyph.width : left;

        preGlyph = glyph;
    }
}

export function setGlyphLeft(glyph: IDocumentSkeletonGlyph, left: number = 0) {
    glyph.left = left;
}

export function addGlyphToDivide(
    divide: IDocumentSkeletonDivide,
    glyphGroup: IDocumentSkeletonGlyph[],
    offsetLeft: number = 0
) {
    if (divide.glyphGroup.length === 0 && glyphGroup.length > 0) {
        removeGlyphAutoSpacing(glyphGroup[0], 0);
        // a line that begins inside a run with a character border opens its box again, with the room (text-border)
        applyTextBorderEdge(glyphGroup[0], 0);
    }
    applyGlyphKerning(glyphGroup);
    let left = offsetLeft;
    const previous = divide.glyphGroup[divide.glyphGroup.length - 1];
    if (previous?.kerningAdjustment != null && glyphGroup.length) {
        const adjustment = getGlyphPairKerningAdjustment(previous, glyphGroup[0]);
        const delta = adjustment - previous.kerningAdjustment;
        previous.width += delta;
        previous.kerningAdjustment = adjustment;
        left += delta;
    }
    setGlyphGroupLeft(glyphGroup, left);

    // Set glyph parent pointer.
    for (const glyph of glyphGroup) {
        glyph.parent = divide;
    }

    divide.glyphGroup.push(...glyphGroup);
}

export function removeGlyphAutoSpacing(glyph: IDocumentSkeletonGlyph, side: 0 | 1): void {
    const autoSpacing = glyph.autoSpacing;
    if (!autoSpacing || autoSpacing[side] === 0) {
        return;
    }
    const spacing = autoSpacing[side];
    glyph.width -= spacing;
    glyph.adjustability.shrinkability[side] -= spacing / 2;
    glyph.adjustability.stretchability[side] = Math.max(0, glyph.adjustability.stretchability[side] - spacing / 2);
    if (side === 0) {
        glyph.xOffset -= spacing;
    }
    autoSpacing[side] = 0;
}

function _getMaxBoundingBox(glyph: IDocumentSkeletonGlyph, bulletBBox: IDocumentSkeletonBoundingBox) {
    const { ba: spanAscent, bd: spanDescent } = glyph.bBox;
    const { ba: bulletAscent, bd: bulletDescent } = bulletBBox;

    if (spanAscent + spanDescent > bulletAscent + bulletDescent) {
        return glyph.bBox;
    }

    return bulletBBox;
}

export function glyphShrinkRight(glyph: IDocumentSkeletonGlyph, amount: number) {
    glyph.width -= amount;
    glyph.adjustability.shrinkability[1] -= amount;
}

export function glyphShrinkLeft(glyph: IDocumentSkeletonGlyph, amount: number) {
    glyph.width -= amount;
    glyph.xOffset -= amount;
    glyph.adjustability.shrinkability[0] -= amount;
    if (isCjkRightAlignedPunctuation(glyph.content)) {
        glyph.leadingPunctuationCompression = (glyph.leadingPunctuationCompression ?? 0) + amount;
    }
}

export function preserveLineStartPunctuationSpace(glyph: IDocumentSkeletonGlyph): void {
    if (!isCjkRightAlignedPunctuation(glyph.content)) {
        return;
    }
    const compressed = glyph.leadingPunctuationCompression ?? 0;
    glyph.width += compressed;
    glyph.xOffset += compressed;
    glyph.leadingPunctuationCompression = 0;
    glyph.adjustability.shrinkability[0] = 0;
}
