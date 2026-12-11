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

import type { IDocumentData, ITable } from '@univerjs/core';
import {
    BooleanNumber,
    DataStreamTreeTokenType,
    DocumentDataModel,
    DocumentFlavor,
    DrawingTypeEnum,
    LocaleService,
    LocaleType,
    ObjectRelativeFromH,
    ObjectRelativeFromV,
    PositionedObjectLayoutType,
    PresetListType,
    SpacingRule,
    TableAlignmentType,
    TableLayoutType,
    TableRowHeightRule,
    TableSizeType,
    TableTextWrapType,
    Univer,
} from '@univerjs/core';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { DocumentViewModel } from '../../view-model/document-view-model';
import { DocumentSkeleton } from '../doc-skeleton';
import { FontCache } from '../shaping-engine/font-cache';
import { resetContext } from '../tools';

const T = DataStreamTreeTokenType;
const P = T.PARAGRAPH;

function normalize(value: unknown, seen = new Set<unknown>()): unknown {
    if (value == null || typeof value !== 'object') {
        return typeof value === 'number' && Object.is(value, -0) ? 0 : value;
    }
    if (seen.has(value)) {
        return '[cycle]';
    }
    seen.add(value);
    try {
        if (value instanceof Map) {
            return [...value.entries()].map(([key, entry]) => [key, normalize(entry, seen)]);
        }
        if (Array.isArray(value)) {
            return value.map((entry) => normalize(entry, seen));
        }
        return Object.fromEntries(Object.entries(value).filter(([key]) => key !== 'parent').map(([key, entry]) => [key, normalize(entry, seen)]));
    } finally {
        seen.delete(value);
    }
}

/** A paragraph, a table of `rows` rows of `lines` lines each (the first `header` rows repeat), and a paragraph after it. */
function document(rows: number, lines: (row: number) => number, header = 0, cantSplit = false, bullets = false): IDocumentData {
    const margin = { start: { v: 4 }, end: { v: 4 }, top: { v: 0 }, bottom: { v: 0 } };
    const border = { color: { rgb: '#000000' }, width: { v: 1 }, dashStyle: 1 };
    const table = `${T.TABLE_START}${Array.from({ length: rows }, (_, row) =>
        `${T.TABLE_ROW_START}${T.TABLE_CELL_START}${Array.from({ length: lines(row) }, (_, line) => `r${row}l${line}${P}`).join('')}${T.SECTION_BREAK}${T.TABLE_CELL_END}${T.TABLE_ROW_END}`).join('')}${T.TABLE_END}`;
    const before = `Before${P}`;
    const dataStream = `${before}${table}After${P}${T.SECTION_BREAK}`;
    const source = {
        tableId: 't',
        align: TableAlignmentType.START,
        indent: { v: 0 },
        textWrap: TableTextWrapType.NONE,
        position: { positionH: { relativeFrom: ObjectRelativeFromH.PAGE }, positionV: { relativeFrom: ObjectRelativeFromV.PAGE } },
        dist: { distT: 0, distB: 0, distL: 0, distR: 0 },
        size: { type: TableSizeType.SPECIFIED, width: { v: 300 } },
        layout: TableLayoutType.FIXED,
        cellMargin: margin,
        tableColumns: [{ size: { type: TableSizeType.SPECIFIED, width: { v: 300 } } }],
        tableRows: Array.from({ length: rows }, (_, row) => ({
            cantSplit: cantSplit ? BooleanNumber.TRUE : BooleanNumber.FALSE,
            ...(row < header ? { isFirstRow: BooleanNumber.TRUE, repeatHeaderRow: BooleanNumber.TRUE } : {}),
            trHeight: { hRule: TableRowHeightRule.AUTO, val: { v: 0 } },
            tableCells: [{ margin, borderTop: border, borderBottom: border, borderLeft: border, borderRight: border }],
        })),
    } as unknown as ITable;
    return {
        id: 'table-rows',
        body: {
            dataStream,
            paragraphs: Array.from(dataStream).flatMap((token, startIndex) => token === P
                ? [{
                    startIndex,
                    paragraphId: `p-${startIndex}`,
                    paragraphStyle: { lineSpacing: 16, spacingRule: SpacingRule.EXACT, snapToGrid: BooleanNumber.FALSE },
                    ...(bullets && startIndex > before.length && startIndex < before.length + table.length
                        ? { bullet: { listType: PresetListType.ORDER_LIST, listId: 'cells', nestingLevel: startIndex % 2 } }
                        : {}),
                }]
                : []),
            sectionBreaks: Array.from(dataStream).flatMap((token, startIndex) => token === T.SECTION_BREAK ? [{ startIndex, sectionId: `s-${startIndex}` }] : []),
            tables: [{ tableId: 't', startIndex: before.length, endIndex: before.length + table.length }],
        },
        tableSource: { t: source },
        documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, textStyle: { ff: 'Arial', fs: 11 }, pageSize: { width: 400, height: 220 }, marginLeft: 20, marginRight: 20, marginTop: 20, marginBottom: 20 },
    };
}

// A layout of a cell that clears the anchors of the drawings of the document (resetContext of a cell whose float
// made it lay out again, the Mosaico before page 305): calculate() lays the table out inside its paragraph, the
// incremental layout first in slices, then lays the paragraph out again from a checkpoint with the slices it built.
vi.mock('../block/table', async (importOriginal) => {
    const original = await importOriginal<typeof import('../block/table')>();
    return {
        ...original,
        createTableSkeletons: (...args: Parameters<typeof original.createTableSkeletons>) => {
            if (args[0].deferSlicedTableLayout == null) {
                resetContext(args[0]);
            }
            return original.createTableSkeletons(...args);
        },
        startTableSkeletonsBuild: (...args: Parameters<typeof original.startTableSkeletonsBuild>) => {
            resetContext(args[0]);
            return original.startTableSkeletonsBuild(...args);
        },
    };
});

describe('the anchors of the drawings a layout of a cell clears', () => {
    let univer: Univer;
    let locale: LocaleService;
    beforeEach(() => {
        Reflect.set(FontCache, '_context', null);
        FontCache.invalidateMetrics(() => true);
        vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
            font: '',
            measureText(this: CanvasRenderingContext2D, value: string) {
                return { width: value.length * 4, fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2, actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2 };
            },
        } as unknown as CanvasRenderingContext2D);
        univer = new Univer();
        locale = univer.__getInjector().get(LocaleService);
        locale.setLocale(LocaleType.EN_US);
    });
    afterEach(() => {
        univer.dispose();
        vi.restoreAllMocks();
    });

    /** The document of 40 rows with a picture in line in an indented paragraph before the table, after `lead`. */
    function withPicture(lead = '', fillers = 0): IDocumentData {
        const base = document(40, () => 1);
        const picture = `${lead}Pic ${T.CUSTOM_BLOCK} after${P}${Array.from({ length: fillers }, (_, n) => `f${n}${P}`).join('')}`;
        const dataStream = `${picture}${base.body!.dataStream}`;
        const shift = picture.length;
        return {
            ...base,
            body: {
                ...base.body!,
                dataStream,
                customBlocks: [{ startIndex: lead.length + 4, blockId: 'picture' }],
                paragraphs: [
                    ...Array.from(picture).flatMap((token, startIndex) => token === P
                        ? [{
                            startIndex,
                            paragraphId: `pic-${startIndex}`,
                            paragraphStyle: { ...base.body!.paragraphs![0].paragraphStyle, ...(startIndex === picture.indexOf(P) ? { indentStart: { v: 24 } } : {}) },
                        }]
                        : []),
                    ...base.body!.paragraphs!.map((paragraph) => ({ ...paragraph, startIndex: paragraph.startIndex + shift })),
                ],
                sectionBreaks: base.body!.sectionBreaks!.map((item) => ({ ...item, startIndex: item.startIndex + shift })),
                tables: base.body!.tables!.map((table) => ({ ...table, startIndex: table.startIndex + shift, endIndex: table.endIndex + shift })),
            },
            drawings: {
                picture: {
                    drawingId: 'picture',
                    unitId: 'table-rows',
                    subUnitId: 'table-rows',
                    drawingType: DrawingTypeEnum.DRAWING_IMAGE,
                    layoutType: PositionedObjectLayoutType.INLINE,
                    behindDoc: BooleanNumber.FALSE,
                    distT: 0,
                    distB: 0,
                    distL: 0,
                    distR: 0,
                    docTransform: {
                        size: { width: 20, height: 10 },
                        positionH: { relativeFrom: ObjectRelativeFromH.PAGE, posOffset: 0 },
                        positionV: { relativeFrom: ObjectRelativeFromV.PARAGRAPH, posOffset: 0 },
                        angle: 0,
                    },
                },
            },
            drawingsOrder: ['picture'],
        } as unknown as IDocumentData;
    }

    it('places the inline drawings before the table as calculate() does, with the anchors cleared', () => {
        const snapshot = withPicture();
        const skeletonOf = () => DocumentSkeleton.create(new DocumentViewModel(new DocumentDataModel(structuredClone(snapshot))), locale, { isolateIncrementalPublications: false });
        const whole = skeletonOf();
        whole.calculate();
        const steps = skeletonOf();
        const generation = steps.startIncrementalLayout({ reason: 'initial' });
        for (let slice = 0; slice < 10_000 && !steps.stepIncrementalLayout(generation, 0, 1).complete; slice++) {
            // one block a slice
        }
        const drawing = (skeleton: DocumentSkeleton) => skeleton.getSkeletonData()!.pages[0].skeDrawings.get('picture')!;
        // calculate() places it at the end of its pass, when the layout of the cell has cleared the anchor
        expect(drawing(whole).blockAnchorLeft ?? 0).toBe(0);
        expect([drawing(steps).blockAnchorLeft, drawing(steps).blockAnchorTop]).toEqual([drawing(whole).blockAnchorLeft, drawing(whole).blockAnchorTop]);
        expect(normalize(steps.getSkeletonData()!.pages)).toEqual(normalize(whole.getSkeletonData()!.pages));
        whole.dispose();
        steps.dispose();
    });

    it('clears the anchors when an edit meets the layout before, which cleared them after the page it meets', () => {
        // The layout of an edit before the table meets the layout before on a page before the table: calculate() ends
        // with the anchors the layout of the cell left, none of the paragraphs before it.
        const snapshot = withPicture('', 30);
        const next = withPicture('xx', 30);
        const skeleton = DocumentSkeleton.create(new DocumentViewModel(new DocumentDataModel(structuredClone(snapshot))), locale, { isolateIncrementalPublications: false });
        skeleton.calculate();
        skeleton.getViewModel().reset(new DocumentDataModel(structuredClone(next)));
        const invalidation = { oldStart: 0, oldEnd: 0, newEnd: 2 };
        const generation = skeleton.startIncrementalLayout({ reason: 'edit', anchor: 0, priorityAnchor: 2, invalidation });
        let slices = 0;
        for (; slices < 10_000 && !skeleton.stepIncrementalLayout(generation, 0, 1).complete; slices++) {
            // one block a slice
        }
        // it met the layout before: it did not lay the table out again
        expect(slices).toBeLessThan(20);
        const whole = DocumentSkeleton.create(new DocumentViewModel(new DocumentDataModel(structuredClone(next))), locale, { isolateIncrementalPublications: false });
        whole.calculate();
        const drawing = (target: DocumentSkeleton) => target.getSkeletonData()!.pages[0].skeDrawings.get('picture')!;
        expect([drawing(skeleton).blockAnchorLeft, drawing(skeleton).blockAnchorTop]).toEqual([drawing(whole).blockAnchorLeft, drawing(whole).blockAnchorTop]);
        expect(normalize(skeleton.getSkeletonData()!.pages)).toEqual(normalize(whole.getSkeletonData()!.pages));
        whole.dispose();
        skeleton.dispose();
    });
});
