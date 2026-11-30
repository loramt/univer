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

import {
    BooleanNumber,
    DataStreamTreeTokenType,
    DocumentFlavor,
    ObjectRelativeFromH,
    ObjectRelativeFromV,
    PositionedObjectLayoutType,
    SpacingRule,
} from '@univerjs/core';
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { IDocumentSkeletonPage } from '../../../../basics/i-document-skeleton-cached';
import { createParagraphLayoutTestBed } from '../block/paragraph/__tests__/create-paragraph-layout-test-bed';
import { DocumentSkeleton } from '../doc-skeleton';
import { FontCache } from '../shaping-engine/font-cache';

const T = DataStreamTreeTokenType;
const P = T.PARAGRAPH;

/**
 * A paragraph of a line of 16 px, then a paragraph with a drawing of 50 px, text above and below it, anchored to that
 * paragraph and keeping 20 px from the text above it: it covers the line of the paragraph before.
 */
function topBottomDrawing(flavor: DocumentFlavor, distT = 20, offset = 0) {
    Reflect.set(FontCache, '_context', null);
    FontCache.invalidateMetrics(() => true);
    vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
        font: '',
        measureText(this: CanvasRenderingContext2D, value: string) {
            return { width: value.length * 4, fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2, actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2 };
        },
    } as unknown as CanvasRenderingContext2D);
    const first = 'Prima';
    const content = `${first}${P}${T.CUSTOM_BLOCK}Dopo${P}`;
    const dataStream = `${content}${T.SECTION_BREAK}`;
    const bed = createParagraphLayoutTestBed(content, {
        body: {
            dataStream,
            paragraphs: Array.from(dataStream).flatMap((token, startIndex) => token === P
                ? [{ startIndex, paragraphId: `p-${startIndex}`, paragraphStyle: { lineSpacing: 16, spacingRule: SpacingRule.EXACT, snapToGrid: BooleanNumber.FALSE } }]
                : []),
            sectionBreaks: [{ sectionId: 's', startIndex: dataStream.length - 1 }],
            customBlocks: [{ startIndex: content.indexOf(T.CUSTOM_BLOCK), blockId: 'box' }],
        },
        drawings: {
            box: {
                drawingId: 'box',
                layoutType: PositionedObjectLayoutType.WRAP_TOP_AND_BOTTOM,
                distT,
                distB: 0,
                distL: 0,
                distR: 0,
                docTransform: {
                    angle: 0,
                    positionH: { relativeFrom: ObjectRelativeFromH.COLUMN, posOffset: 0 },
                    positionV: { relativeFrom: ObjectRelativeFromV.PARAGRAPH, posOffset: offset },
                    size: { width: 100, height: 50 },
                },
            },
        },
        documentStyle: { documentFlavor: flavor, textStyle: { ff: 'Arial', fs: 11 }, pageSize: { width: 440, height: 600 }, marginLeft: 20, marginRight: 20, marginTop: 20, marginBottom: 20 },
    });
    return { bed, firstEnd: first.length, after: content.length - 1 };
}

/**
 * Thirty paragraphs of a line of 16 px, a paragraph with a drawing of 50 px, text above and below it, anchored to that
 * paragraph 200 px below its top (past the body of 560 px), and a paragraph after it.
 */
function bottomDrawing(flavor: DocumentFlavor) {
    Reflect.set(FontCache, '_context', null);
    FontCache.invalidateMetrics(() => true);
    vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
        font: '',
        measureText(this: CanvasRenderingContext2D, value: string) {
            return { width: value.length * 4, fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2, actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2 };
        },
    } as unknown as CanvasRenderingContext2D);
    const filler = Array.from({ length: 30 }, (_, index) => `R${index}${P}`).join('');
    const content = `${filler}${T.CUSTOM_BLOCK}Ancora ${'testo '.repeat(40)}${P}Dopo${P}`;
    const dataStream = `${content}${T.SECTION_BREAK}`;
    const bed = createParagraphLayoutTestBed(content, {
        body: {
            dataStream,
            paragraphs: Array.from(dataStream).flatMap((token, startIndex) => token === P
                ? [{ startIndex, paragraphId: `p-${startIndex}`, paragraphStyle: { lineSpacing: 16, spacingRule: SpacingRule.EXACT, snapToGrid: BooleanNumber.FALSE } }]
                : []),
            sectionBreaks: [{ sectionId: 's', startIndex: dataStream.length - 1 }],
            customBlocks: [{ startIndex: content.indexOf(T.CUSTOM_BLOCK), blockId: 'box' }],
        },
        drawings: {
            box: {
                drawingId: 'box',
                layoutType: PositionedObjectLayoutType.WRAP_TOP_AND_BOTTOM,
                distT: 0,
                distB: 0,
                distL: 0,
                distR: 0,
                docTransform: {
                    angle: 0,
                    positionH: { relativeFrom: ObjectRelativeFromH.COLUMN, posOffset: 0 },
                    positionV: { relativeFrom: ObjectRelativeFromV.PARAGRAPH, posOffset: 200 },
                    size: { width: 100, height: 50 },
                },
            },
        },
        documentStyle: { documentFlavor: flavor, textStyle: { ff: 'Arial', fs: 11 }, pageSize: { width: 440, height: 600 }, marginLeft: 20, marginRight: 20, marginTop: 20, marginBottom: 20 },
    });
    return { bed, after: content.indexOf(`Dopo${P}`) - 1, next: content.length - 1 };
}

function lineTops(page: IDocumentSkeletonPage, paragraphIndex: number): number[] {
    return page.sections.flatMap((section) => section.columns.flatMap((column) => column.lines
        .filter((line) => line.paragraphIndex === paragraphIndex)
        .map((line) => section.top + line.top)));
}

describe('a drawing with the text above and below it, anchored to its paragraph', () => {
    afterEach(() => vi.restoreAllMocks());

    // The bench's probe caselle-flusso, W6: Word keeps the box where its paragraph stood when it placed it, and lays out
    // below the box the lines before it that it covers; its paragraph follows them. Univer moved the box with it.
    it('stays where its paragraph stood when it was placed, in a Word document', () => {
        const { bed, firstEnd, after } = topBottomDrawing(DocumentFlavor.TRADITIONAL);
        const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
        try {
            skeleton.calculate();
            const page = skeleton.getSkeletonData()!.pages[0];
            const box = page.skeDrawings.get('box')!;
            // the line of 16 before it: where the paragraph of the box began, from the top of the text
            expect(box.aTop).toBeCloseTo(16, 1);
            // the line it covers, from 20 above it, goes below it, and its paragraph after that line
            const first = lineTops(page, firstEnd);
            expect(first[0]).toBeGreaterThanOrEqual(box.aTop + box.height - 0.01);
            expect(lineTops(page, after)[0]).toBeCloseTo(first[0] + 16, 1);
        } finally {
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    });

    it('leaves above it, in a Word document, the line that only touches it', () => {
        // The verifier's probes v9-ad-casella and vi-ancore: a drawing anchored to a paragraph with no room above it
        // begins where the line before ends; that line keeps its place, and the drawing its paragraph's.
        const { bed, firstEnd, after } = topBottomDrawing(DocumentFlavor.TRADITIONAL, 0);
        const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
        try {
            skeleton.calculate();
            const page = skeleton.getSkeletonData()!.pages[0];
            const box = page.skeDrawings.get('box')!;
            expect(lineTops(page, firstEnd)[0]).toBeCloseTo(0, 1);
            expect(box.aTop).toBeCloseTo(16, 1);
            expect(lineTops(page, after)[0]).toBeGreaterThanOrEqual(box.aTop + box.height - 0.01);
        } finally {
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    });

    it('ends on the bottom margin where its offset would send it below, in a Word document', () => {
        // The bench's probe caselle-flusso, W11: a box 200 pt below its paragraph, past the foot of the page, ends on
        // the bottom margin in Word, its paragraph above it, and the paragraph after it goes to the next page; Univer
        // left the box below the page and the paragraph after it on the page.
        const { bed, after, next } = bottomDrawing(DocumentFlavor.TRADITIONAL);
        const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
        try {
            skeleton.calculate();
            const pages = skeleton.getSkeletonData()!.pages;
            const box = pages[0].skeDrawings.get('box')!;
            // a body of 600 - 20 - 20 px: the box of 50 ends on it, not at 480 + 200
            expect(box.aTop + box.height).toBeCloseTo(560, 1);
            // its paragraph stays above it; the paragraph after it, at 496, would cover it, and below it has no room
            expect(lineTops(pages[0], after)[0]).toBeCloseTo(480, 0);
            expect(lineTops(pages[0], next)).toEqual([]);
            expect(lineTops(pages[1], next)).toEqual([0]);
        } finally {
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
        // other documents keep the offset
        const modern = bottomDrawing(DocumentFlavor.MODERN);
        const other = DocumentSkeleton.create(modern.bed.viewModel, modern.bed.ctx.docsConfig.localeService);
        try {
            other.calculate();
            const box = other.getSkeletonData()!.pages.flatMap((page) => [...page.skeDrawings.values()]).find((drawing) => drawing.drawingId === 'box')!;
            expect(box.aTop + box.height).toBeGreaterThan(560 + 1);
        } finally {
            modern.bed.viewModel.dispose();
            modern.bed.dataModel.dispose();
        }
    });

    it('follows its paragraph in other documents, as before', () => {
        const { bed } = topBottomDrawing(DocumentFlavor.MODERN);
        const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
        try {
            skeleton.calculate();
            expect(skeleton.getSkeletonData()!.pages[0].skeDrawings.get('box')!.aTop).toBeGreaterThan(16 + 1);
        } finally {
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    });
});
