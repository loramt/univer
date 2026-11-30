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

import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { IDocumentSkeletonFontStyle } from '../../../../../basics/i-document-skeleton-cached';
import type { IFontGlyphMetrics } from '../font-cache';
import { getPairKerningAdjustment } from '../../model/glyph';
import { FontCache } from '../font-cache';

// A face of 1000 units per em with three glyphs, the kerning of "ab" and a size-adjust for the scaled family.
const advances = new Map([[0x61, 500], [0x62, 600], [0x20, 250]]);
const extents = new Map<number, [number, number]>([[0x61, [-10, 480]], [0x62, [-200, 700]], [0x20, [0, 0]]]);
const face = (sizeAdjust = 1): IFontGlyphMetrics => ({
    unitsPerEm: 1000,
    sizeAdjust,
    advance: (codePoint) => advances.get(codePoint),
    extent: (codePoint) => extents.get(codePoint),
    kerning: (left, right) => (left === 0x61 && right === 0x62 ? -50 : 0),
});
const plain = face();
const scaled = face(0.9884);
// A face of Windows that the page draws with an open one: "a" is drawn 0.45 em wide, "b" 0.6 em, the space without
// tables (drawn with no tables: undefined).
const measuredOnly: IFontGlyphMetrics = {
    ...face(),
    drawnAdvance: (codePoint) => (codePoint === 0x61 ? 0.45 : codePoint === 0x62 ? 0.6 : undefined),
};

const style = (family: string, kerning: 'normal' | 'none' = 'none', fontFileMetrics = true): IDocumentSkeletonFontStyle => ({
    fontFileMetrics,
    fontString: `normal normal 10pt ${family}, serif`,
    fontCache: `normal normal 10pt ${family}`,
    fontSize: 10,
    originFontSize: 10,
    fontFamily: family,
    fontKerning: kerning,
});

describe('text measured from the font files', () => {
    beforeEach(() => {
        // The canvas: four pixels a character at 11 pt, whatever the face.
        vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
            font: '',
            measureText(this: CanvasRenderingContext2D, value: string) {
                const match = this.font.match(/([\d.]+)(pt|px)/);
                const ratio = (match ? Number(match[1]) * (match[2] === 'px' ? 0.75 : 1) : 11) / 11;
                return { width: value.length * 4 * ratio, fontBoundingBoxAscent: 8 * ratio, fontBoundingBoxDescent: 2 * ratio, actualBoundingBoxAscent: 7 * ratio, actualBoundingBoxDescent: 1 * ratio };
            },
        } as unknown as CanvasRenderingContext2D);
        Reflect.set(FontCache, '_context', null);
        FontCache.invalidateMetrics(() => true);
        FontCache.setFontGlyphMetricsResolver((family) => (family === 'Fake' ? plain : family === 'Scaled' ? scaled : family === 'Windows' ? measuredOnly : undefined));
    });

    afterEach(() => {
        FontCache.setFontGlyphMetricsResolver(null);
        vi.restoreAllMocks();
    });

    // The canvas of each system measures the advances otherwise (Linux 1.7e-3 px off at 1024 px for a face of 1000
    // units per em): Word documents take them, and the extents of the drawings, from the tables of the faces.
    it('takes the advances and the drawings of a Word document from the tables of its faces', () => {
        const size = FontCache.getTextSize('ab', style('Fake'), true);
        expect(size.width).toBeCloseTo((1100 / 1000) * (10 / 0.75), 10);
        expect(size.aba).toBeCloseTo(0.7 * (10 / 0.75), 10);
        expect(size.abd).toBeCloseTo(0.2 * (10 / 0.75), 10);
        // the scale the page draws a family at applies to its tables as to its drawing
        expect(FontCache.getTextSize('ab', style('Scaled'), true).width).toBeCloseTo(1.1 * 0.9884 * (10 / 0.75), 10);
    });

    // The tables of a font of Windows measure a Word document that an open font draws (the twenty-ninth check): its
    // glyphs are drawn scaled across to Word's advances, so that they neither touch nor leave Word's gaps.
    it('scales the glyphs an open font draws to the advances of the face that measures them', () => {
        expect(FontCache.getFontFileDrawScale('a', style('Windows').fontString)).toBeCloseTo(0.5 / 0.45, 10);
        expect(FontCache.getFontFileDrawScale('ab', style('Windows').fontString)).toBeCloseTo(1.1 / 1.05, 10);
        // a character drawn with no tables, and the faces that draw themselves, keep their drawing
        expect(FontCache.getFontFileDrawScale('a ', style('Windows').fontString)).toBeUndefined();
        expect(FontCache.getFontFileDrawScale('ab', style('Fake').fontString)).toBeUndefined();
        expect(FontCache.getFontFileDrawScale('ab', style('Other').fontString)).toBeUndefined();
    });

    it('measures on the canvas a text with a character the tables do not have, and the documents that are not Word', () => {
        const canvas = FontCache.getTextSize('ac', style('Other'), true).width;
        expect(FontCache.getTextSize('ac', style('Fake'), true).width).toBeCloseTo(canvas, 10);
        expect(FontCache.getTextSize('ab', style('Fake'), false).width).toBeCloseTo(2 * 4 * (10 / 11), 10);
    });

    it('takes the kerning of w:kern from the tables of the face', () => {
        expect(getPairKerningAdjustment('a', 'b', style('Fake', 'normal'))).toBeCloseTo((-50 / 1000) * (10 / 0.75), 10);
        expect(getPairKerningAdjustment('b', 'a', style('Fake', 'normal'))).toBe(0);
        expect(getPairKerningAdjustment('a', 'b', style('Fake', 'none'))).toBe(0);
    });

    // A document that is not Word, or a cell of a sheet, kerns on the canvas as it did before the tables (KN of the
    // twelfth check): the canvas of the test has no kerning.
    it('kerns on the canvas the runs of documents that are not Word', () => {
        expect(getPairKerningAdjustment('a', 'b', style('Fake', 'normal', false))).toBe(0);
    });
});
