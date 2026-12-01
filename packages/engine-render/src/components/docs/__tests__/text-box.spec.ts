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

import type { IDocDrawingBase } from '@univerjs/core';
import { AlignTypeH, BooleanNumber, DataStreamTreeTokenType, DocumentFlavor, ObjectRelativeFromH, ObjectRelativeFromV, PositionedObjectLayoutType, SpacingRule } from '@univerjs/core';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { IDocumentSkeletonDrawing } from '../../../basics/i-document-skeleton-cached';
import type { UniverRenderingContext } from '../../../context';
import { setupRenderTestEnv } from '../../../__tests__/render-test-utils';
import { Canvas } from '../../../canvas';
import { Documents } from '../document';
import { createParagraphLayoutTestBed } from '../layout/block/paragraph/__tests__/create-paragraph-layout-test-bed';
import { DocumentSkeleton } from '../layout/doc-skeleton';
import { FontCache } from '../layout/shaping-engine/font-cache';
import { drawDocTextBoxShape, getDocTextBox, getDocTextBoxFlowStarts, getDocTextBoxFrame } from '../text-box';

function skeletonDrawing(origin: Partial<IDocDrawingBase>, aLeft = 10, aTop = 20): IDocumentSkeletonDrawing {
    return {
        drawingId: 'box',
        aLeft,
        aTop,
        width: 120,
        height: 40,
        angle: 0,
        initialState: true,
        drawingOrigin: origin as IDocDrawingBase,
        columnLeft: 0,
        isPageBreak: false,
        lineTop: 0,
        lineHeight: 0,
        blockAnchorTop: 0,
    };
}

const page = { pageWidth: 600, pageHeight: 800, marginLeft: 70, marginRight: 50 };

describe('text boxes', () => {
    it('reads the text box of a drawing, only when it has a content', () => {
        expect(getDocTextBox({ textBox: { body: { dataStream: 'A\r\n' } } } as unknown as IDocDrawingBase)?.body.dataStream).toBe('A\r\n');
        expect(getDocTextBox({ textBox: {} } as unknown as IDocDrawingBase)).toBeUndefined();
        expect(getDocTextBox({} as IDocDrawingBase)).toBeUndefined();
    });

    it('places the frame as the drawings are placed: from the page, its margins, or the segment', () => {
        const size = { width: 120, height: 40 };
        // offsets from the edges of the page, as the footer box of the Mosaico
        expect(getDocTextBoxFrame(skeletonDrawing({
            layoutType: PositionedObjectLayoutType.WRAP_NONE,
            docTransform: {
                size,
                positionH: { relativeFrom: ObjectRelativeFromH.PAGE, posOffset: 75 },
                positionV: { relativeFrom: ObjectRelativeFromV.PAGE, posOffset: 1045 / 1.5 },
                angle: 0,
            },
        } as Partial<IDocDrawingBase>), 700, 70, page)).toEqual({ left: 75, top: 1045 / 1.5, width: 120, height: 40 });
        // PC1: from the inside margin, elsewhere on a page with an even number
        const inside = skeletonDrawing({
            layoutType: PositionedObjectLayoutType.WRAP_NONE,
            docTransform: {
                size,
                positionH: { relativeFrom: ObjectRelativeFromH.PAGE, posOffset: 21, evenPosOffset: 515 },
                positionV: { relativeFrom: ObjectRelativeFromV.PAGE, posOffset: 14, evenPosOffset: 765 },
                angle: 0,
            },
        } as Partial<IDocDrawingBase>);
        expect(getDocTextBoxFrame(inside, 700, 70, { ...page, pageNumber: 1 })).toEqual({ left: 21, top: 14, width: 120, height: 40 });
        expect(getDocTextBoxFrame(inside, 700, 70, { ...page, pageNumber: 2 })).toEqual({ left: 515, top: 765, width: 120, height: 40 });
        // centred between the margins, below its paragraph
        expect(getDocTextBoxFrame(skeletonDrawing({
            layoutType: PositionedObjectLayoutType.WRAP_SQUARE,
            docTransform: {
                size,
                positionH: { relativeFrom: ObjectRelativeFromH.MARGIN, align: AlignTypeH.CENTER },
                positionV: { relativeFrom: ObjectRelativeFromV.PARAGRAPH, posOffset: 0 },
                angle: 0,
            },
        } as Partial<IDocDrawingBase>), 50, 70, page)).toEqual({ left: 70 + (480 - 120) / 2, top: 70, width: 120, height: 40 });
        // in line: where the line put it in the segment
        expect(getDocTextBoxFrame(skeletonDrawing({
            layoutType: PositionedObjectLayoutType.INLINE,
            docTransform: { size, positionH: { relativeFrom: ObjectRelativeFromH.PAGE, posOffset: 300 }, positionV: { relativeFrom: ObjectRelativeFromV.PAGE, posOffset: 300 }, angle: 0 },
        } as Partial<IDocDrawingBase>), 50, 70, page)).toEqual({ left: 80, top: 70, width: 120, height: 40 });
    });

    it('moves a box anchored to the bottom margin by the room a taller footer takes from the margin', () => {
        // The bench's probe caselle-testata, F2: Word measures a box of the footer 7 pt into the bottom margin from the
        // bottom of the body, which the footer pushes up, and the converter put it from the margin of the file.
        const pushed = { ...page, marginBottom: 100, originMarginBottom: 60 };
        const box = (align: string | null, posOffset = 750) => skeletonDrawing({
            layoutType: PositionedObjectLayoutType.WRAP_NONE,
            docTransform: {
                size: { width: 120, height: 20 },
                positionH: { relativeFrom: ObjectRelativeFromH.PAGE, posOffset: 75 },
                positionV: { relativeFrom: ObjectRelativeFromV.PAGE, posOffset },
                angle: 0,
            },
            wordAnchor: { v: { relativeFrom: 'bottomMargin', align }, at: [{}, { relativeFrom: ObjectRelativeFromV.PAGE, posOffset: 750 }] },
        } as unknown as Partial<IDocDrawingBase>);
        expect(getDocTextBoxFrame(box(null), 700, 70, pushed).top).toBeCloseTo(710);
        // in the middle of the margin by half of it, at its foot not at all
        expect(getDocTextBoxFrame(box('center'), 700, 70, pushed).top).toBeCloseTo(730);
        expect(getDocTextBoxFrame(box('bottom'), 700, 70, pushed).top).toBeCloseTo(750);
        // a margin the footer does not push, and a box moved from where the converter put it, stay where they are
        expect(getDocTextBoxFrame(box(null), 700, 70, { ...pushed, marginBottom: 60 }).top).toBeCloseTo(750);
        expect(getDocTextBoxFrame(box(null, 740), 700, 70, pushed).top).toBeCloseTo(740);
    });

    it('draws the shape with its line centred on the frame, the corners of a rounded rectangle as arcs', () => {
        const ctx = {
            save: vi.fn(),
            restore: vi.fn(),
            beginPath: vi.fn(),
            closePath: vi.fn(),
            rect: vi.fn(),
            moveTo: vi.fn(),
            lineTo: vi.fn(),
            bezierCurveTo: vi.fn(),
            fill: vi.fn(),
            stroke: vi.fn(),
            setLineDash: vi.fn(),
        } as unknown as UniverRenderingContext & Record<string, ReturnType<typeof vi.fn>>;
        const frame = { left: 10, top: 20, width: 300, height: 60 };
        drawDocTextBoxShape(ctx, { geometry: 'rect', line: { color: '#196B24', width: 2.5, dash: 'dash' } }, frame);
        expect(ctx.rect).toHaveBeenCalledWith(10, 20, 300, 60);
        expect(ctx.stroke).toHaveBeenCalledTimes(1);
        expect(ctx.fill).not.toHaveBeenCalled();
        expect(ctx.lineWidth).toBe(2.5);
        expect(ctx.setLineDash).toHaveBeenCalledWith([10, 7.5]);

        drawDocTextBoxShape(ctx, { geometry: 'flowChartAlternateProcess', fill: { color: '#FFFFFF' }, line: { color: '#196B24', width: 2.5 } }, frame);
        expect(ctx.bezierCurveTo).toHaveBeenCalledTimes(4);
        // the corner radius of the alternate process: a sixth of the shortest side
        expect(ctx.moveTo).toHaveBeenCalledWith(10 + 10, 20);
        expect(ctx.fill).toHaveBeenCalledTimes(1);

        (ctx.stroke as unknown as ReturnType<typeof vi.fn>).mockClear();
        drawDocTextBoxShape(ctx, { geometry: 'rect' }, frame);
        expect(ctx.stroke).not.toHaveBeenCalled();
    });
});

describe('linked text boxes', () => {
    it('starts each box of a chain with the first line that does not fit in the boxes before it', () => {
        const lines: Array<[number, number]> = [[0, 10], [10, 20], [20, 30], [30, 40]];
        expect(getDocTextBoxFlowStarts(lines, [25, 30])).toEqual([0, 20]);
        expect(getDocTextBoxFlowStarts(lines, [25, 15, 100])).toEqual([0, 20, 30]);
        // a box the text does not reach shows nothing
        expect(getDocTextBoxFlowStarts(lines, [100, 50])).toEqual([0, Number.POSITIVE_INFINITY]);
    });
});

describe('text boxes on the page', () => {
    let env: { restore: () => void };
    let canvas: Canvas;

    beforeEach(() => {
        env = setupRenderTestEnv();
        canvas = new Canvas({ width: 800, height: 900, pixelRatio: 1 });
    });

    afterEach(() => {
        canvas.dispose();
        env.restore();
        vi.restoreAllMocks();
    });

    /** Draws a page with a text box anchored at the given place: the glyphs where they land, the rectangles. */
    function drawBox(
        verticalAlign: 'top' | 'middle' | 'bottom',
        { lines = ['Casella'], height = 80, width = 200, autoFit = false, wrap = true, left = 100 }: {
            lines?: string[];
            height?: number;
            width?: number;
            autoFit?: boolean;
            wrap?: boolean;
            left?: number;
        } = {}
    ) {
        const dataStream = `${lines.join('\r')}\r\n`;
        let index = -1;
        const paragraphs = lines.map((line, number) => {
            index += line.length + 1;
            return {
                startIndex: index,
                paragraphId: `box-paragraph-${number}`,
                paragraphStyle: { spacingRule: SpacingRule.EXACT, lineSpacing: 14, snapToGrid: BooleanNumber.FALSE },
            };
        });
        const box = {
            drawingId: 'box',
            unitId: 'test-doc',
            subUnitId: 'test-doc',
            drawingType: 0,
            imageSourceType: 'BASE64',
            source: 'data:image/svg+xml;base64,PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciLz4=',
            transform: { width, height, left: 0, top: 0, angle: 0 },
            docTransform: {
                size: { width, height },
                positionH: { relativeFrom: ObjectRelativeFromH.PAGE, posOffset: left },
                positionV: { relativeFrom: ObjectRelativeFromV.PAGE, posOffset: 300 },
                angle: 0,
            },
            layoutType: PositionedObjectLayoutType.WRAP_NONE,
            behindDoc: 0,
            distT: 0,
            distB: 0,
            distL: 0,
            distR: 0,
            textBox: {
                body: {
                    dataStream,
                    textRuns: [{ st: 0, ed: dataStream.length, ts: { fs: 12 } }],
                    paragraphs,
                    sectionBreaks: [{ startIndex: dataStream.length - 1, sectionId: 'box-section' }],
                },
                insets: { left: 10, top: 6, right: 10, bottom: 6 },
                verticalAlign,
                autoFit,
                wrap,
                shape: { geometry: 'rect', line: { color: '#196B24', width: 2 } },
            },
        };
        const bed = createParagraphLayoutTestBed('A\bB', {
            documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, pageSize: { width: 600, height: 800 } },
            body: {
                customBlocks: [{ startIndex: 1, blockId: 'box' }],
                textRuns: [{ st: 0, ed: 5, ts: { fs: 12 } }],
                paragraphs: [{ startIndex: 3, paragraphId: 'anchor' }],
                sectionBreaks: [{ startIndex: 4, sectionId: 'section' }],
            },
            drawings: { box },
            drawingsOrder: ['box'],
        });
        const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
        const documents = bed.injector.createInstance(Documents, `text-box-${verticalAlign}-${lines.length}-${height}`, skeleton, { pageMarginLeft: 0, pageMarginTop: 0 });
        try {
            skeleton.calculate();
            const ctx = canvas.getContext();
            // where each glyph lands on the page: its origin through the transform of the context
            const glyphs: Array<{ text: string; x: number; y: number }> = [];
            const fillText = ctx.fillText.bind(ctx);
            const text = vi.spyOn(ctx, 'fillText').mockImplementation((value: string, x: number, y: number) => {
                const m = ctx.getTransform();
                glyphs.push({ text: String(value), x: m.a * x + m.c * y + m.e, y: m.b * x + m.d * y + m.f });
                fillText(value, x, y);
            });
            const rect = vi.spyOn(ctx, 'rect');
            documents.draw(ctx);
            const rects = rect.mock.calls.map((call) => call.slice(0, 4));
            text.mockRestore();
            rect.mockRestore();
            return { glyphs, rects };
        } finally {
            documents.dispose();
            skeleton.dispose();
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    }

    it('draws nothing of a box wholly outside the page, as Word, and all of one that reaches into it', () => {
        // CT2 of the twenty-first check: W9 of v3-caselle-flusso lies past the right edge of the page, and Word's PDF
        // has neither the box nor its text. The page is 600 wide.
        const outside = drawBox('top', { lines: ['Fuori'], left: 620 });
        expect(outside.glyphs.some((glyph) => glyph.text === 'F')).toBe(false);
        const across = drawBox('top', { lines: ['Dentro'], left: 550 });
        expect(across.glyphs.some((glyph) => glyph.text === 'D')).toBe(true);
    });

    it('lays the content out in the frame of the drawing, within its insets and at its vertical anchor', () => {
        const top = drawBox('top');
        expect(top.glyphs.map((glyph) => glyph.text).join('')).toContain('Casella');
        // the shape where Word puts the frame, the text cut at the bottom of the room inside the insets
        expect(top.rects).toContainEqual([100, 300, 200, 80]);
        expect(top.rects).toContainEqual([100, 306, 200, 68]);
        const at = (drawn: typeof top) => drawn.glyphs.find((glyph) => glyph.text.startsWith('C'))!;
        expect(at(top).x).toBeGreaterThanOrEqual(110 - 0.01);
        expect(at(top).y).toBeGreaterThanOrEqual(306);
        // middle and bottom move the content by a half and by all of what the room leaves under it
        const middle = at(drawBox('middle')).y - at(top).y;
        const bottom = at(drawBox('bottom')).y - at(top).y;
        expect(middle).toBeGreaterThan(0);
        expect(bottom).toBeCloseTo(2 * middle, 5);
        expect(at(top).y + bottom).toBeLessThanOrEqual(374);
    });

    it('starts a content taller than its box at the top inset, and cuts the lines below the room', () => {
        // D3 and D4 of the verifier's probe v3-caselle-stili: with the text at the bottom or in the middle of a box too
        // low for it, Word starts it at the top inset and hides what does not fit below; the first lines went above
        // the box and were lost. The lines below the room are in Word's PDF, cut by the box (O1 of caselle-ancore).
        const lines = ['R1 riga', 'R2 riga', 'R3 riga', 'R4 riga', 'R5 riga', 'R6 riga', 'R7 riga', 'R8 riga'];
        const first = (drawn: ReturnType<typeof drawBox>) => drawn.glyphs.find((glyph) => glyph.text.startsWith('R'))!;
        const top = drawBox('top', { lines, height: 60 });
        for (const align of ['middle', 'bottom'] as const) {
            expect(first(drawBox(align, { lines, height: 60 })).y).toBeCloseTo(first(top).y, 5);
        }
        const text = top.glyphs.map((glyph) => glyph.text).join('');
        // all the lines are drawn, in the room of 48 px inside the insets that cuts them
        expect(text).toContain('R1');
        expect(text).toContain('R8');
        expect(top.rects).toContainEqual([100, 306, 200, 48]);
    });

    it('gives a box that fits its text the height of its lines, and the width of the longest when they do not wrap', () => {
        // The bench's probe caselle-adatta (spAutoFit): A1 and A2 grow to their lines, A3 shrinks to its one line and
        // widens to it; the saved size kept the text that did not fit out of the box.
        // the shape of the frame, where the box is anchored on the page
        const shape = (drawn: ReturnType<typeof drawBox>) => drawn.rects.find((rect) => rect[0] === 100 && rect[1] === 300)!;
        const three = drawBox('top', { lines: ['Uno', 'Due', 'Tre'], height: 20, autoFit: true });
        const one = drawBox('top', { lines: ['Uno'], height: 200, autoFit: true });
        // lines of 14 px and insets of 6 above and below
        expect(shape(three)[3]).toBeCloseTo(3 * 14 + 12, 3);
        expect(shape(one)[3]).toBeCloseTo(14 + 12, 3);
        expect(three.glyphs.map((glyph) => glyph.text).join('')).toContain('Tre');
        // without autoFit the box keeps its size
        expect(shape(drawBox('top', { lines: ['Uno'], height: 200 }))[3]).toBe(200);
        // a line that does not wrap takes the box as wide as it is, with the insets: 32 characters of 5 px
        vi.spyOn(FontCache, 'getTextSize').mockImplementation((content: string) => ({
            width: content.length * 5,
            ba: 9,
            bd: 3,
            aba: 9,
            abd: 3,
            sp: 0,
            sbr: 0,
            sbo: 0,
            spr: 0,
            spo: 0,
        }));
        const wide = drawBox('top', { lines: ['Una riga lunga che non va a capo'], width: 50, autoFit: true, wrap: false });
        expect(shape(wide)[2]).toBeCloseTo(32 * 5 + 20, 3);
        expect(shape(wide)[3]).toBeCloseTo(14 + 12, 3);
    });

    it('flows the text of the first box of a chain into the next box, as Word', () => {
        // C1 of the third independent verification: the second box of a chain has no content of its own, and the
        // text that does not fit in the first was lost, cut by its frame.
        const frameOf = (left: number, top: number, height: number) => ({
            unitId: 'test-doc',
            subUnitId: 'test-doc',
            drawingType: 0,
            imageSourceType: 'BASE64',
            source: 'data:image/svg+xml;base64,PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciLz4=',
            transform: { width: 200, height, left: 0, top: 0, angle: 0 },
            docTransform: {
                size: { width: 200, height },
                positionH: { relativeFrom: ObjectRelativeFromH.PAGE, posOffset: left },
                positionV: { relativeFrom: ObjectRelativeFromV.PAGE, posOffset: top },
                angle: 0,
            },
            layoutType: PositionedObjectLayoutType.WRAP_NONE,
            behindDoc: 0,
            distT: 0,
            distB: 0,
            distL: 0,
            distR: 0,
        });
        const insets = { left: 10, top: 6, right: 10, bottom: 6 };
        const text = 'Uno\rDue\rTre\rQuattro\r\n';
        // lines 15 px high, whatever the font metrics of the test canvas
        const paragraphs = [3, 7, 11, 19].map((startIndex, index) => ({
            startIndex,
            paragraphId: `p${index}`,
            paragraphStyle: { spacingRule: SpacingRule.EXACT, lineSpacing: 15, snapToGrid: BooleanNumber.FALSE },
        }));
        const flow = { head: 'first', rooms: [40, 100], width: 200 };
        const first = {
            ...frameOf(100, 100, 52),
            drawingId: 'first',
            textBox: {
                body: { dataStream: text, textRuns: [{ st: 0, ed: 21, ts: { fs: 12 } }], paragraphs, sectionBreaks: [{ startIndex: 20, sectionId: 's' }] },
                insets,
                flow: { ...flow, order: 0 },
            },
        };
        const second = {
            ...frameOf(350, 300, 112),
            drawingId: 'second',
            textBox: {
                body: { dataStream: '\r\n', paragraphs: [{ startIndex: 0, paragraphId: 'e' }], sectionBreaks: [{ startIndex: 1, sectionId: 'e' }] },
                insets,
                flow: { ...flow, order: 1 },
            },
        };
        const bed = createParagraphLayoutTestBed('A\b\bB', {
            documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, pageSize: { width: 600, height: 800 } },
            body: {
                customBlocks: [{ startIndex: 1, blockId: 'first' }, { startIndex: 2, blockId: 'second' }],
                textRuns: [{ st: 0, ed: 6, ts: { fs: 12 } }],
                paragraphs: [{ startIndex: 4, paragraphId: 'anchor' }],
                sectionBreaks: [{ startIndex: 5, sectionId: 'section' }],
            },
            drawings: { first, second },
            drawingsOrder: ['first', 'second'],
        });
        const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
        const documents = bed.injector.createInstance(Documents, 'text-box-chain', skeleton, { pageMarginLeft: 0, pageMarginTop: 0 });
        try {
            skeleton.calculate();
            const ctx = canvas.getContext();
            const glyphs: Array<{ text: string; x: number; y: number }> = [];
            const fillText = ctx.fillText.bind(ctx);
            vi.spyOn(ctx, 'fillText').mockImplementation((value: string, x: number, y: number) => {
                const m = ctx.getTransform();
                glyphs.push({ text: String(value), x: m.a * x + m.c * y + m.e, y: m.b * x + m.d * y + m.f });
                fillText(value, x, y);
            });
            const rect = vi.spyOn(ctx, 'rect');
            documents.draw(ctx);
            const rects = rect.mock.calls.map((call) => call.slice(0, 4) as number[]);
            const inSecond = glyphs.filter((glyph) => glyph.x >= 350 && glyph.y >= 300);
            const inFirst = glyphs.filter((glyph) => glyph.x < 350 && glyph.y < 300);
            // the first box shows the lines that fit in its room, cut where the next line starts
            const firstClip = rects.find((r) => r[0] === 100 && r[1] === 106)!;
            expect(firstClip[3]).toBeLessThanOrEqual(40);
            expect(inFirst.filter((glyph) => glyph.text === 'U').length).toBe(1);
            // the second box goes on with the text, from the top of its room
            const t = inSecond.find((glyph) => glyph.text === 'T')!;
            const q = inSecond.find((glyph) => glyph.text === 'Q')!;
            expect(t.x).toBeGreaterThanOrEqual(360 - 0.01);
            expect(t.y).toBeGreaterThan(306);
            expect(t.y).toBeLessThan(306 + 20);
            expect(q.y).toBeGreaterThan(t.y);
            // each box draws its own lines only: none of the first box above the room of the second
            const secondClip = rects.find((r) => r[0] === 350 && r[1] === 306)!;
            expect(secondClip[3]).toBe(100);
            expect(inSecond.some((glyph) => glyph.text === 'U' || glyph.text === 'D')).toBe(false);
            expect(inFirst.some((glyph) => glyph.text === 'T' || glyph.text === 'Q')).toBe(false);
        } finally {
            documents.dispose();
            skeleton.dispose();
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    });
    it('draws a box anchored in a table cell, from where the text of the cell starts', () => {
        // CT1 of the twentieth check: a box anchored to a paragraph of a cell (caselle-flusso W10, v3-caselle-flusso
        // W8) is laid out in the cell's page; it was not drawn, and its text was missing. Word draws it in the cell.
        vi.spyOn(FontCache, 'getTextSize').mockImplementation((content: string) => ({
            width: content.length * 5,
            ba: 9,
            bd: 3,
            aba: 9,
            abd: 3,
            sp: 0,
            sbr: 0,
            sbo: 0,
            spr: 0,
            spo: 0,
        }));
        const T = DataStreamTreeTokenType;
        const tableStream = `${T.TABLE_START}${T.TABLE_ROW_START}${T.TABLE_CELL_START}\bCell\r\n${T.TABLE_CELL_END}${T.TABLE_ROW_END}${T.TABLE_END}`;
        const dataStream = `${tableStream}\rAfter\r\n`;
        const boxStream = 'Wbox\r\n';
        const box = {
            drawingId: 'cell-box',
            unitId: 'test-doc',
            subUnitId: 'test-doc',
            drawingType: 0,
            imageSourceType: 'BASE64',
            source: 'data:image/svg+xml;base64,PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciLz4=',
            transform: { width: 60, height: 30, left: 0, top: 0, angle: 0 },
            docTransform: {
                size: { width: 60, height: 30 },
                positionH: { relativeFrom: ObjectRelativeFromH.COLUMN, posOffset: 0 },
                positionV: { relativeFrom: ObjectRelativeFromV.PARAGRAPH, posOffset: 0 },
                angle: 0,
            },
            layoutType: PositionedObjectLayoutType.WRAP_SQUARE,
            behindDoc: 0,
            distT: 0,
            distB: 0,
            distL: 0,
            distR: 0,
            textBox: {
                body: {
                    dataStream: boxStream,
                    textRuns: [{ st: 0, ed: boxStream.length, ts: { fs: 12 } }],
                    paragraphs: [{ startIndex: 4, paragraphId: 'box-paragraph', paragraphStyle: { spacingRule: SpacingRule.EXACT, lineSpacing: 14 } }],
                    sectionBreaks: [{ startIndex: boxStream.length - 1, sectionId: 'box-section' }],
                },
                insets: { left: 4, top: 4, right: 4, bottom: 4 },
                verticalAlign: 'top',
                shape: { geometry: 'rect', line: { color: '#196B24', width: 1 } },
            },
        };
        const bed = createParagraphLayoutTestBed('', {
            documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, pageSize: { width: 600, height: 800 } },
            body: {
                dataStream,
                customBlocks: [{ startIndex: 3, blockId: 'cell-box' }],
                textRuns: [{ st: 0, ed: dataStream.length, ts: { fs: 12 } }],
                paragraphs: [...dataStream.matchAll(/\r/g)].filter((match) => match.index !== tableStream.length).map((match, index) => ({ paragraphId: `p-${index}`, startIndex: match.index })),
                sectionBreaks: [{ sectionId: 'cell', startIndex: dataStream.indexOf('\n') }, { sectionId: 'body', startIndex: dataStream.length - 1 }],
                tables: [{ tableId: 'table', startIndex: 0, endIndex: tableStream.length }],
            },
            tableSource: { table: {
                tableId: 'table',
                align: 0,
                indent: { v: 0 },
                textWrap: 0,
                size: { type: 0, width: { v: 300 } },
                cellMargin: { top: { v: 6 }, bottom: { v: 0 }, start: { v: 8 }, end: { v: 0 } },
                tableRows: [{ tableCells: [{}], trHeight: { val: { v: 0 }, hRule: 0 } }],
                tableColumns: [{ size: { type: 0, width: { v: 300 } } }],
            } },
            drawings: { 'cell-box': box },
            drawingsOrder: ['cell-box'],
        });
        const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
        const documents = bed.injector.createInstance(Documents, 'text-box-in-cell', skeleton, { pageMarginLeft: 0, pageMarginTop: 0 });
        try {
            skeleton.calculate();
            const page = skeleton.getSkeletonData()!.pages[0];
            const table = page.skeTables.get('table')!;
            const cell = table.rows[0].cells[0];
            const drawing = cell.skeDrawings.get('cell-box')!;
            expect(drawing).toBeDefined();
            const ctx = canvas.getContext();
            const glyphs: Array<{ text: string; x: number; y: number }> = [];
            const fillText = ctx.fillText.bind(ctx);
            const text = vi.spyOn(ctx, 'fillText').mockImplementation((value: string, x: number, y: number) => {
                const m = ctx.getTransform();
                glyphs.push({ text: String(value), x: m.a * x + m.c * y + m.e, y: m.b * x + m.d * y + m.f });
                fillText(value, x, y);
            });
            documents.draw(ctx);
            text.mockRestore();
            const w = glyphs.find((glyph) => glyph.text === 'W');
            expect(w).toBeDefined();
            // the box's left: the page margin, the table, the cell and its margin, and where the layout put the box
            const left = page.marginLeft + table.left + cell.left + cell.marginLeft + drawing.aLeft;
            expect(w!.x).toBeCloseTo(left + 4, 1);
            const top = page.marginTop + table.top + table.rows[0].top + cell.marginTop + drawing.aTop;
            expect(w!.y).toBeGreaterThan(top + 4);
            expect(w!.y).toBeLessThan(top + 4 + 14 + 1);
        } finally {
            documents.dispose();
            skeleton.dispose();
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    });
});
