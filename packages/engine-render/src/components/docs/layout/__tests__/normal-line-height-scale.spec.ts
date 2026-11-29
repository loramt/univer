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

import { BooleanNumber, DocumentFlavor, SpacingRule } from '@univerjs/core';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { createParagraphLayoutTestBed } from '../block/paragraph/__tests__/create-paragraph-layout-test-bed';
import { DocumentSkeleton } from '../doc-skeleton';
import { FontCache } from '../shaping-engine/font-cache';
import { clearFontCreateConfigCache } from '../tools';

const SIZE = 1333 + 21 / 64;
// Arial as Word lays it out: the ascent with the line gap, and the descent, given to the face as overrides
const ARIAL = { ascent: 0.938, descent: 0.2119, lineGap: 0 };

/**
 * The tops of the lines of ten paragraphs of single automatic spacing in Arial at 11 pt, laid out at a scale of the
 * screen. The DOM measures the "normal" line height as Chrome does at that scale: each part of it rounded to the
 * pixels of the screen (X1 of the ninth check: Arial 1533 px at 1000 pt at scale 2, 1534 at scale 1).
 */
function lineTopsAt(scale: number): number[] {
    vi.stubGlobal('devicePixelRatio', scale);
    vi.spyOn(HTMLElement.prototype, 'getBoundingClientRect').mockImplementation(() => ({
        height: 2 * (Math.round(scale * SIZE * ARIAL.ascent) + Math.round(scale * SIZE * ARIAL.descent)) / scale,
    } as DOMRect));
    vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
        font: '',
        measureText(this: CanvasRenderingContext2D, value: string) {
            const match = this.font.match(/([\d.]+)(pt|px)/);
            const ratio = (match ? Number(match[1]) * (match[2] === 'px' ? 0.75 : 1) : 11) / 11;
            return { width: value.length * 4 * ratio, fontBoundingBoxAscent: 8 * ratio, fontBoundingBoxDescent: 2 * ratio, actualBoundingBoxAscent: 8 * ratio, actualBoundingBoxDescent: 2 * ratio };
        },
    } as unknown as CanvasRenderingContext2D);
    Reflect.set(FontCache, '_context', null);
    FontCache.invalidateMetrics(() => true);
    clearFontCreateConfigCache();
    FontCache.setFontLineMetricsResolver((family) => family === 'Arial' ? ARIAL : undefined);
    const content = Array.from({ length: 10 }, (_, index) => `Riga ${index}`).join('\r');
    const dataStream = `${content}\r\n`;
    const bed = createParagraphLayoutTestBed(content, {
        body: {
            dataStream,
            textRuns: [{ st: 0, ed: dataStream.length, ts: { ff: 'Arial', fs: 11 } }],
            paragraphs: [...dataStream.matchAll(/\r/g)].map((match) => ({
                startIndex: match.index!,
                paragraphId: `p-${match.index}`,
                paragraphStyle: { lineSpacing: 1, spacingRule: SpacingRule.AUTO, snapToGrid: BooleanNumber.FALSE },
            })),
            sectionBreaks: [{ sectionId: 'main', startIndex: dataStream.length - 1 }],
        },
        documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, textStyle: { ff: 'Arial', fs: 11 }, pageSize: { width: 400, height: 600 }, marginTop: 20, marginBottom: 20, marginLeft: 20, marginRight: 20 },
    });
    const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
    try {
        skeleton.calculate();
        return skeleton.getSkeletonData()!.pages.flatMap((page) => page.sections.flatMap((section) => section.columns.flatMap((column) => column.lines.map((line) => section.top + line.top))));
    } finally {
        skeleton.dispose();
        bed.viewModel.dispose();
        bed.dataModel.dispose();
    }
}

describe('the layout of a Word document at every scale of the screen', () => {
    afterEach(() => {
        FontCache.setFontLineMetricsResolver(null);
        FontCache.invalidateMetrics(() => true);
        vi.unstubAllGlobals();
        vi.restoreAllMocks();
    });

    // The lines of automatic spacing take the single line height of their font, which the layout computes from the
    // line metrics of the face as Word does, for the editor and the PDF alike. Measured in the DOM, it follows the
    // scale of the screen and the zoom of the browser, and the editor broke lines elsewhere than the PDF.
    it.each([1.25, 1.5, 2, 3])('puts the lines at scale %s where it puts them at scale 1', (scale) => {
        const reference = lineTopsAt(1);
        expect(reference).toHaveLength(10);
        // the ascent and the descent summed: at 11 pt a line of 16.865 px
        expect(reference[1] - reference[0]).toBeCloseTo((0.938 + 0.2119) * (4 / 3) * 11, 6);
        expect(lineTopsAt(scale)).toEqual(reference);
    });
});
