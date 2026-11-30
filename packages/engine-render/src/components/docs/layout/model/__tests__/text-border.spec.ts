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

import type { IParagraphBorder } from '@univerjs/core';
import { DashStyleType, DocumentFlavor } from '@univerjs/core';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createParagraphLayoutTestBed } from '../../block/paragraph/__tests__/create-paragraph-layout-test-bed';
import { DocumentSkeleton } from '../../doc-skeleton';
import { FontCache } from '../../shaping-engine/font-cache';
import { collectTextBorderBoxes } from '../text-border';

const border: IParagraphBorder = { color: { rgb: '#112233' }, width: 1, padding: 2, dashStyle: DashStyleType.SOLID };

/** "AB CD EF" with a second line, "CD" with the border when bordered; the glyphs and lines of the layout. */
function layout(documentFlavor: DocumentFlavor, bordered: boolean, runBorders: Array<IParagraphBorder | undefined> = [bordered ? border : undefined]) {
    const text = 'AB CD EF\rGH';
    const runs = [{ st: 0, ed: 3, ts: {} }, { st: 3, ed: 4, ts: runBorders[0] ? { textBorder: runBorders[0] } : {} }];
    runs.push({ st: 4, ed: 5, ts: (runBorders[1] ?? runBorders[0]) ? { textBorder: runBorders[1] ?? runBorders[0]! } : {} });
    runs.push({ st: 5, ed: text.length + 2, ts: {} });
    const bed = createParagraphLayoutTestBed(text, {
        documentStyle: { documentFlavor },
        body: {
            textRuns: runs,
            paragraphs: [{ startIndex: 8, paragraphId: 'first' }, { startIndex: text.length, paragraphId: 'second' }],
        },
    });
    const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
    skeleton.calculate();
    const lines = skeleton.getSkeletonData()!.pages[0].sections[0].columns[0].lines;
    const glyphs = lines[0].divides.flatMap((divide) => divide.glyphGroup);
    const glyph = (content: string) => glyphs.find((item) => item.content === content)!;
    return {
        lines,
        glyph,
        dispose: () => {
            skeleton.dispose();
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        },
    };
}

describe('Word character borders', () => {
    beforeEach(() => {
        vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
            font: '',
            measureText(this: CanvasRenderingContext2D, text: string) {
                return { width: text.length * 5, fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2, actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2 };
            },
        } as unknown as CanvasRenderingContext2D);
        Reflect.set(FontCache, '_context', null);
        FontCache.invalidateMetrics(() => true);
    });

    afterEach(() => vi.restoreAllMocks());

    it('gives a bordered run the room of its box beside its text and above and below its line', () => {
        // corpus/mosaico/bordi-carattere: Word moves a run with a border of 0.5 pt and a space of 4 pt 4.5 pt right,
        // the text after it 9 pt, the baseline of its line 4.5 pt down and the next line 9 pt.
        const plain = layout(DocumentFlavor.TRADITIONAL, false);
        const boxed = layout(DocumentFlavor.TRADITIONAL, true);
        try {
            const room = 3;
            expect(boxed.glyph('C').left).toBeCloseTo(plain.glyph('C').left);
            expect(boxed.glyph('C').xOffset).toBeCloseTo(plain.glyph('C').xOffset + room);
            expect(boxed.glyph('C').width).toBeCloseTo(plain.glyph('C').width + room);
            expect(boxed.glyph('D').width).toBeCloseTo(plain.glyph('D').width + room);
            expect(boxed.glyph('E').left).toBeCloseTo(plain.glyph('E').left + 2 * room);
            expect(boxed.lines[0].asc).toBeCloseTo(plain.lines[0].asc + room);
            expect(boxed.lines[0].lineHeight).toBeCloseTo(plain.lines[0].lineHeight + 2 * room);
            // the line after it, without a border, keeps its height
            expect(boxed.lines[1].lineHeight).toBeCloseTo(plain.lines[1].lineHeight);
            expect(boxed.lines[1].top).toBeCloseTo(plain.lines[1].top + 2 * room);
        } finally {
            plain.dispose();
            boxed.dispose();
        }
    });

    it('keeps two runs with the same border in one box, and gives each border of its own a box', () => {
        const plain = layout(DocumentFlavor.TRADITIONAL, false);
        const same = layout(DocumentFlavor.TRADITIONAL, true, [border, { ...border }]);
        const other = layout(DocumentFlavor.TRADITIONAL, true, [border, { ...border, padding: 4 }]);
        try {
            const span = (result: ReturnType<typeof layout>) => result.glyph('E').left - result.glyph('C').left;
            // one box: the room (3) before C and after D only
            expect(same.glyph('D').xOffset).toBeCloseTo(plain.glyph('D').xOffset);
            expect(span(same)).toBeCloseTo(span(plain) + 2 * 3);
            // two boxes: C closes its own (3) and D opens and closes one of 1 + 4
            expect(other.glyph('D').xOffset).toBeCloseTo(plain.glyph('D').xOffset + 5);
            expect(other.glyph('D').left - other.glyph('C').left).toBeCloseTo(plain.glyph('D').left - plain.glyph('C').left + 2 * 3);
            expect(span(other)).toBeCloseTo(span(plain) + 2 * 3 + 2 * 5);
        } finally {
            plain.dispose();
            same.dispose();
            other.dispose();
        }
    });

    it('closes the box at the end of each line of a run that goes on to the next line, and opens it again', () => {
        // BC1 of the twenty-first check (the verifier's p21-bordo-acapo): Word gives a run with a border that breaks
        // over lines the room of its box at both ends of every line; the spaces at the end of a line hang outside it.
        // A line of 360 px, 5 px a character, a room of 3: "AB CDE " and the run "aaaa bbbb ... tttt".
        // 5 px a character at 12 pt, which the font cache measures at a larger size
        vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
            font: '',
            measureText(this: CanvasRenderingContext2D, text: string) {
                return { width: text.length * 320, fontBoundingBoxAscent: 512, fontBoundingBoxDescent: 128, actualBoundingBoxAscent: 512, actualBoundingBoxDescent: 128 };
            },
        } as unknown as CanvasRenderingContext2D);
        Reflect.set(FontCache, '_context', null);
        FontCache.invalidateMetrics(() => true);
        const words = Array.from({ length: 20 }, (_, index) => String.fromCharCode(97 + index).repeat(4));
        const prefix = 'AB CDE ';
        const run = words.join(' ');
        const text = `${prefix}${run} end`;
        const bed = createParagraphLayoutTestBed(text, {
            documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL },
            body: {
                textRuns: [
                    { st: 0, ed: prefix.length, ts: { fs: 12 } },
                    { st: prefix.length, ed: prefix.length + run.length, ts: { fs: 12, textBorder: border } },
                    { st: prefix.length + run.length, ed: text.length + 2, ts: { fs: 12 } },
                ],
            },
        });
        const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
        try {
            skeleton.calculate();
            const lines = skeleton.getSkeletonData()!.pages[0].sections[0].columns[0].lines;
            const glyphsOf = (line: number) => lines[line].divides.flatMap((divide) => divide.glyphGroup);
            const first = glyphsOf(0);
            const second = glyphsOf(1);
            // "llll" ends at 333 + 3 of room: "mmmm" would end at 358, and with its room at 361, past the line
            const last = first.filter((glyph) => glyph.content.trim() !== '').pop()!;
            expect(last.content).toBe('l');
            expect(last.width).toBeCloseTo(5 + 3);
            expect(last.left + last.width).toBeCloseTo(336);
            expect(second[0].content).toBe('m');
            expect(second[0].left).toBeCloseTo(0);
            expect(second[0].xOffset).toBeCloseTo(3);
            expect(second[0].width).toBeCloseTo(5 + 3);
            // one box on each line, the first closed after "llll" without the space after it
            const box = collectTextBorderBoxes(first);
            expect(box).toHaveLength(1);
            expect(box[0].right).toBeCloseTo(last.left + last.width);
            expect(collectTextBorderBoxes(second)[0].left).toBeCloseTo(0);
        } finally {
            skeleton.dispose();
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    });

    it('leaves the text of a document not from Word where it is', () => {
        const plain = layout(DocumentFlavor.MODERN, false);
        const boxed = layout(DocumentFlavor.MODERN, true);
        try {
            expect(boxed.glyph('E').left).toBeCloseTo(plain.glyph('E').left);
            expect(boxed.lines[0].lineHeight).toBeCloseTo(plain.lines[0].lineHeight);
        } finally {
            plain.dispose();
            boxed.dispose();
        }
    });
});
