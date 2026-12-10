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

import type { ITable } from '@univerjs/core';
import {
    BooleanNumber,
    DataStreamTreeTokenType,
    DocumentFlavor,
    ObjectRelativeFromH,
    ObjectRelativeFromV,
    SpacingRule,
    TableAlignmentType,
    TableLayoutType,
    TableRowHeightRule,
    TableSizeType,
    TableTextWrapType,
} from '@univerjs/core';
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { IDocumentSkeletonPage } from '../../../../basics/i-document-skeleton-cached';
import { DocumentViewModel } from '../../view-model/document-view-model';
import { createParagraphLayoutTestBed } from '../block/paragraph/__tests__/create-paragraph-layout-test-bed';
import { DocumentSkeleton } from '../doc-skeleton';
import { createSkeletonCellPages, startSkeletonCellPagesBuild, stepSkeletonCellPagesBuild } from '../model/page';
import { FontCache } from '../shaping-engine/font-cache';

const T = DataStreamTreeTokenType;
const P = T.PARAGRAPH;

/**
 * A cell 400 wide holding a line, an empty paragraph, a floating table of the cell's width anchored `offset` above
 * its paragraph, and that paragraph: the probe tabelle-flottanti F1 of the bench, as the Mosaico of Golden Group has it
 * on its page 317.
 */
function floatingTableInCell(offset: number, linesAfter = 0) {
    Reflect.set(FontCache, '_context', null);
    FontCache.invalidateMetrics(() => true);
    vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
        font: '',
        measureText(this: CanvasRenderingContext2D, value: string) {
            return { width: value.length * 4, fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2, actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2 };
        },
    } as unknown as CanvasRenderingContext2D);
    const cell = (content: string) => `${T.TABLE_CELL_START}${content}${T.SECTION_BREAK}${T.TABLE_CELL_END}`;
    const inner = `${T.TABLE_START}${Array.from({ length: 3 }, (_, row) => `${T.TABLE_ROW_START}${cell(`R${row}${P}`)}${T.TABLE_ROW_END}`).join('')}${T.TABLE_END}`;
    const content = `Prima${P}${P}${inner}Dopo${P}${Array.from({ length: linesAfter }, (_, line) => `L${line}${P}`).join('')}`;
    const outer = `${T.TABLE_START}${T.TABLE_ROW_START}${cell(content)}${T.TABLE_ROW_END}${T.TABLE_END}`;
    const dataStream = `${outer}${P}${T.SECTION_BREAK}`;
    const empty = outer.indexOf(`${P}${P}`) + 1;
    const after = outer.indexOf(`Dopo${P}`) + 4;
    const margin = { start: { v: 0 }, end: { v: 0 }, top: { v: 0 }, bottom: { v: 0 } };
    const table = (tableId: string, rows: number, wrap: boolean): ITable => ({
        tableId,
        align: TableAlignmentType.START,
        indent: { v: 0 },
        textWrap: wrap ? TableTextWrapType.WRAP : TableTextWrapType.NONE,
        position: wrap
            ? { positionH: { relativeFrom: ObjectRelativeFromH.MARGIN, posOffset: 0 }, positionV: { relativeFrom: ObjectRelativeFromV.PARAGRAPH, posOffset: offset } }
            : { positionH: { relativeFrom: ObjectRelativeFromH.PAGE }, positionV: { relativeFrom: ObjectRelativeFromV.PAGE } },
        dist: { distT: 0, distB: 0, distL: wrap ? 9 : 0, distR: wrap ? 9 : 0 },
        size: { type: TableSizeType.SPECIFIED, width: { v: wrap ? 396 : 400 } },
        layout: TableLayoutType.FIXED,
        cellMargin: margin,
        tableColumns: [{ size: { type: TableSizeType.SPECIFIED, width: { v: wrap ? 396 : 400 } } }],
        tableRows: Array.from({ length: rows }, () => ({ cantSplit: BooleanNumber.FALSE, trHeight: { hRule: TableRowHeightRule.AUTO, val: { v: 0 } }, tableCells: [{ margin }] })),
    } as unknown as ITable);
    const bed = createParagraphLayoutTestBed(outer, {
        body: {
            dataStream,
            paragraphs: Array.from(dataStream).flatMap((token, startIndex) => token === P ? [{ startIndex, paragraphId: `p-${startIndex}`, paragraphStyle: { lineSpacing: 16, spacingRule: SpacingRule.EXACT, snapToGrid: BooleanNumber.FALSE } }] : []),
            sectionBreaks: Array.from(dataStream).flatMap((token, startIndex) => token === T.SECTION_BREAK ? [{ startIndex, sectionId: `s-${startIndex}` }] : []),
            tables: [{ tableId: 'outer', startIndex: 0, endIndex: outer.length }, { tableId: 'inner', startIndex: outer.indexOf(inner), endIndex: outer.indexOf(inner) + inner.length }],
        },
        tableSource: { outer: table('outer', 1, false), inner: table('inner', 3, true) },
        documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, textStyle: { ff: 'Arial', fs: 11 }, pageSize: { width: 440, height: 600 }, marginLeft: 20, marginRight: 20, marginTop: 20, marginBottom: 20 },
    });
    return { bed, empty, after };
}

function lineTop(page: IDocumentSkeletonPage, paragraphIndex: number): number | undefined {
    for (const section of page.sections) {
        for (const column of section.columns) {
            for (const line of column.lines) {
                if (line.paragraphIndex === paragraphIndex) {
                    return section.top + line.top;
                }
            }
        }
    }
    return undefined;
}

describe('a floating table with no room beside it', () => {
    afterEach(() => vi.restoreAllMocks());

    // Word places the table from where its paragraph stands, 8 above it here, and lays out below the table the lines
    // before it that the table covers: the empty paragraph before it goes below it, and its paragraph after that.
    it('lays out below itself the line before it that it covers', () => {
        const { bed, empty, after } = floatingTableInCell(-8);
        const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
        try {
            skeleton.calculate();
            const page = skeleton.getSkeletonData()!.pages[0];
            const cellPage = [...page.skeTables.values()][0].rows[0].cells[0];
            const inner = cellPage.skeTables.get('inner')!;
            // the table starts 8 above where the empty paragraph ended, its paragraph's place
            expect(inner.top).toBeCloseTo(16 + 16 - 8, 1);
            expect(lineTop(cellPage, empty)).toBeGreaterThanOrEqual(inner.top + inner.height - 0.01);
            expect(lineTop(cellPage, after)).toBeCloseTo(lineTop(cellPage, empty)! + 16, 1);
        } finally {
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    });

    // A cell that goes on to the next page is laid out by the slices of its table, as createTableSkeletons lays it out
    // with createSkeletonCellPages: the incremental layout goes back to the empty paragraph as it does (the Mosaico of
    // Golden Group, page 317, where it left the empty paragraph under the table).
    it('lays out below itself the line before it in a row that goes on to the next page, also in the incremental layout', () => {
        const { bed, empty, after } = floatingTableInCell(-8, 50);
        const skeleton = (isolateIncrementalPublications?: boolean) => DocumentSkeleton.create(
            new DocumentViewModel(bed.dataModel),
            bed.ctx.docsConfig.localeService,
            isolateIncrementalPublications == null ? undefined : { isolateIncrementalPublications }
        );
        const whole = skeleton();
        try {
            whole.calculate();
            const pages = whole.getSkeletonData()!.pages;
            expect(pages.length).toBeGreaterThan(1);
            const cellPage = [...pages[0].skeTables.values()][0].rows[0].cells[0];
            const inner = cellPage.skeTables.get('inner')!;
            expect(lineTop(cellPage, empty)).toBeGreaterThanOrEqual(inner.top + inner.height - 0.01);
            expect(lineTop(cellPage, after)).toBeCloseTo(lineTop(cellPage, empty)! + 16, 1);
            const expected = normalize(whole.getSkeletonData());
            for (const isolated of [false, true]) {
                const steps = skeleton(isolated);
                try {
                    const generation = steps.startIncrementalLayout({ reason: 'initial', priorityAnchor: 0 });
                    for (let slice = 0; slice < 10_000 && !steps.stepIncrementalLayout(generation, 0, 1).complete; slice++) {
                        // one block of work a slice
                    }
                    expect(normalize(steps.getSkeletonData())).toEqual(expected);
                } finally {
                    steps.dispose();
                }
            }
        } finally {
            whole.dispose();
            bed.dataModel.dispose();
        }
    });
});

describe('a cell laid out step by step for a row that goes on to the next page', () => {
    afterEach(() => vi.restoreAllMocks());

    /** The cell of the outer table laid out for 200 of room on its first page: whole, or one paragraph a step. */
    function layoutCell(steps: boolean) {
        const { bed, empty } = floatingTableInCell(-8, 20);
        try {
            const cellNode = bed.viewModel.getChildren()[0].children[0].children[0].children[0].children[0];
            const table = bed.viewModel.getTableByStartIndex(0)!.tableSource;
            let pages;
            if (steps) {
                const state = startSkeletonCellPagesBuild(bed.ctx, bed.viewModel, cellNode, bed.sectionBreakConfig, table, 0, 0, 200, 560, undefined, true);
                while (!stepSkeletonCellPagesBuild(state)) {
                    // one paragraph a step
                }
                expect(state.requiresSyncFallback).toBe(false);
                pages = state.pages;
            } else {
                pages = createSkeletonCellPages(bed.ctx, bed.viewModel, cellNode, bed.sectionBreakConfig, table, 0, 0, 200, 560);
            }
            return { pages: normalize(pages), empty, inner: bed.ctx.floatObjectsCache.get('inner')?.count, first: pages[0] };
        } finally {
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    }

    // The steps go back to the empty paragraph that the floating table covers as createSkeletonCellPages does, on the
    // page they reached: a layout from the first paragraph after the steps found the table already placed in the
    // context, did not go back, and left the empty paragraph under the table (the Mosaico of Golden Group, page 317,
    // where the table had been placed as many times as a table is placed again).
    it('goes back to the paragraph a floating table covers as createSkeletonCellPages does', () => {
        const whole = layoutCell(false);
        const steps = layoutCell(true);
        const inner = (steps.first.skeTables.get('inner'))!;
        expect(lineTop(steps.first, steps.empty)).toBeGreaterThanOrEqual(inner.top + inner.height - 0.01);
        expect(steps.inner).toBe(whole.inner);
        expect(steps.pages).toEqual(whole.pages);
    });
});

/** A skeleton as a plain value, without the links up to the parents. */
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
