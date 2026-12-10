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
import { DocumentViewModel } from '../../view-model/document-view-model';
import { createParagraphLayoutTestBed } from '../block/paragraph/__tests__/create-paragraph-layout-test-bed';
import { DocumentSkeleton } from '../doc-skeleton';
import { FontCache } from '../shaping-engine/font-cache';

const T = DataStreamTreeTokenType;
const P = T.PARAGRAPH;
const border = { color: { rgb: '#000000' }, width: { v: 1 }, dashStyle: 1 };

function tableSource(rows: number): ITable {
    const margin = { start: { v: 4 }, end: { v: 4 }, top: { v: 0 }, bottom: { v: 0 } };
    return {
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
        tableRows: Array.from({ length: rows }, () => ({
            cantSplit: BooleanNumber.FALSE,
            trHeight: { hRule: TableRowHeightRule.AUTO, val: { v: 0 } },
            tableCells: [{ margin, borderTop: border, borderBottom: border, borderLeft: border, borderRight: border }],
        })),
    } as unknown as ITable;
}

/**
 * Lays out `before` paragraphs, a table of `rows` rows of one cell, each a paragraph of `lines[row]` lines (one by
 * default), and a paragraph after it; the paragraphs of the rows in `keep` keep with the next, all of them or, with
 * `firstOnly`, the first one of the cell. Returns the rows each page holds.
 */
function rowsByPage(rows: number, keep: number[], options: { before?: number; flavor?: DocumentFlavor; lines?: Record<number, number>; onlyLast?: boolean } = {}): number[][] {
    return layout(rows, keep, options).pages;
}

/** As rowsByPage, and the page the paragraph after the table starts on. */
function layout(rows: number, keep: number[], { before = 0, flavor = DocumentFlavor.TRADITIONAL, lines = {} as Record<number, number>, onlyLast = false, incremental = false } = {}): { pages: number[][]; after: number } {
    Reflect.set(FontCache, '_context', null);
    FontCache.invalidateMetrics(() => true);
    vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
        font: '',
        measureText(this: CanvasRenderingContext2D, value: string) {
            return { width: value.length * 4, fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2, actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2 };
        },
    } as unknown as CanvasRenderingContext2D);
    const prefix = `Prima${P}`.repeat(before);
    const cellOf = (row: number) => Array.from({ length: lines[row] ?? 1 }, (_, line) => `r${row}l${line}${P}`).join('');
    const table = `${T.TABLE_START}${Array.from({ length: rows }, (_, row) =>
        `${T.TABLE_ROW_START}${T.TABLE_CELL_START}${cellOf(row)}${T.SECTION_BREAK}${T.TABLE_CELL_END}${T.TABLE_ROW_END}`).join('')}${T.TABLE_END}`;
    const content = `${prefix}${table}Dopo${P}`;
    const dataStream = `${content}${T.SECTION_BREAK}`;
    // the paragraph marks of each row, in order
    const marks = new Map<number, number[]>();
    let seen = -1;
    let row: number | undefined;
    Array.from(dataStream).forEach((token, index) => {
        if (token === T.TABLE_ROW_START) {
            row = ++seen;
        } else if (token === T.TABLE_ROW_END) {
            row = undefined;
        } else if (token === P && row !== undefined) {
            marks.set(row, [...(marks.get(row) ?? []), index]);
        }
    });
    const keeps = new Set(keep.flatMap((kept) => {
        const own = marks.get(kept) ?? [];
        return onlyLast ? own.slice(-1) : own.slice(0, 1);
    }));
    const bed = createParagraphLayoutTestBed(content.slice(0, -1), {
        body: {
            dataStream,
            paragraphs: Array.from(dataStream).flatMap((token, startIndex) => token === P
                ? [{
                    startIndex,
                    paragraphId: `p-${startIndex}`,
                    paragraphStyle: {
                        lineSpacing: 16,
                        spacingRule: SpacingRule.EXACT,
                        snapToGrid: BooleanNumber.FALSE,
                        ...(keeps.has(startIndex) ? { keepNext: BooleanNumber.TRUE } : {}),
                    },
                }]
                : []),
            sectionBreaks: Array.from(dataStream).flatMap((token, startIndex) => token === T.SECTION_BREAK ? [{ startIndex, sectionId: `s-${startIndex}` }] : []),
            tables: [{ tableId: 't', startIndex: prefix.length, endIndex: prefix.length + table.length }],
        },
        tableSource: { t: tableSource(rows) },
        documentStyle: { documentFlavor: flavor, textStyle: { ff: 'Arial', fs: 11 }, pageSize: { width: 600, height: 400 }, marginLeft: 20, marginRight: 20, marginTop: 20, marginBottom: 20 },
    });
    const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
    try {
        skeleton.calculate();
        const pages = skeleton.getSkeletonData()!.pages;
        if (incremental) {
            // The incremental layout, one block a slice, ends with the pages of calculate().
            for (const isolateIncrementalPublications of [false, true]) {
                const steps = DocumentSkeleton.create(new DocumentViewModel(bed.dataModel), bed.ctx.docsConfig.localeService, { isolateIncrementalPublications });
                try {
                    const generation = steps.startIncrementalLayout({ reason: 'initial', priorityAnchor: 0 });
                    let complete = false;
                    for (let slice = 0; slice < 5000 && !complete; slice++) {
                        complete = steps.stepIncrementalLayout(generation, 0, 1).complete;
                    }
                    expect(complete).toBe(true);
                    expect(normalize(steps.getSkeletonData()!.pages)).toEqual(normalize(pages));
                } finally {
                    steps.dispose();
                }
            }
        }
        const after = content.length - 1;
        return {
            pages: pages.map((page) => [...page.skeTables.values()]
                .flatMap((slice) => slice.rows.filter((part) => !part.isRepeatRow).map((part) => part.index))),
            after: pages.findIndex((page) => page.sections.some((section) => section.columns.some((column) =>
                column.lines.some((line) => line.paragraphIndex === after)))),
        };
    } finally {
        bed.viewModel.dispose();
        bed.dataModel.dispose();
    }
}

/** Pages as plain values, without the links up to the parents. */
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

describe('a row of a Word table kept with the next one', () => {
    afterEach(() => vi.restoreAllMocks());

    // the last row of the first page when no row keeps with the next
    const lastOfFirstPage = (pages: number[][]) => pages[0][pages[0].length - 1];

    // Word 365, probe righe-keepnext of the bench, K1: the row goes to the next page with the row after it.
    it('goes to the next page with the row after it', () => {
        const last = lastOfFirstPage(rowsByPage(40, []));
        const pages = rowsByPage(40, [last]);
        expect(lastOfFirstPage(pages)).toBe(last - 1);
        expect(pages[1][0]).toBe(last);
    });

    // K6: three rows kept with each other go together.
    it('takes the rows kept with it', () => {
        const last = lastOfFirstPage(rowsByPage(40, []));
        const pages = rowsByPage(40, [last - 2, last - 1, last]);
        expect(lastOfFirstPage(pages)).toBe(last - 3);
        expect(pages[1].slice(0, 4)).toEqual([last - 2, last - 1, last, last + 1]);
    });

    // K8: rows kept with each other from the top of the page break where they would.
    it('stays when the rows kept with each other fill the page', () => {
        const all = Array.from({ length: 40 }, (_, row) => row);
        expect(rowsByPage(40, all)).toEqual(rowsByPage(40, []));
    });

    // K5: only the first paragraph of the row decides.
    it('stays when only a later paragraph of its cell keeps with the next', () => {
        const last = lastOfFirstPage(rowsByPage(40, [], { lines: { 10: 2 } }));
        expect(rowsByPage(40, [last], { lines: { [last]: 2 }, onlyLast: true })).toEqual(rowsByPage(40, [], { lines: { [last]: 2 } }));
    });

    // K9: a row that would split goes whole.
    it('goes whole when it would split', () => {
        const base = rowsByPage(40, []);
        const last = lastOfFirstPage(base);
        const pages = rowsByPage(40, [last], { lines: { [last]: 3 } });
        const split = rowsByPage(40, [], { lines: { [last]: 3 } });
        // without keepNext the row splits over the two pages
        expect(split[0].includes(last) && split[1].includes(last)).toBe(true);
        expect(pages[0].includes(last)).toBe(false);
        expect(pages[1][0]).toBe(last);
    });

    // The rows kept with each other from the first row of a table that does not open its page: it starts on the next.
    it('takes the table to the next page from its first row', () => {
        const base = rowsByPage(3, [], { before: 20 });
        if (base[0].length === 0 || base[0].length === 3) {
            throw new Error(`the table should start on the first page and end on the second: ${JSON.stringify(base)}`);
        }
        const pages = rowsByPage(3, [0, 1], { before: 20 });
        expect(pages[0]).toEqual([]);
        expect(pages[1]).toEqual([0, 1, 2]);
    });

    // K12 (probe righe-keepnext2 of the bench): the last row keeps with the paragraph after the table; where that
    // paragraph goes to the next page, the row goes with it.
    describe('the last row, kept with the paragraph after the table', () => {
        // the paragraphs before a table of two rows that leave its rows on the first page and the paragraph after it on
        // the next one
        const before = (() => {
            for (let count = 0; count < 40; count++) {
                const { pages, after } = layout(2, [], { before: count });
                if (pages[0].length === 2 && after === 1) {
                    return count;
                }
            }
            throw new Error('no layout with the table at the foot of the first page');
        })();

        it('goes to the next page with the paragraph', () => {
            const { pages, after } = layout(2, [1], { before });
            expect(pages.slice(0, 2)).toEqual([[0], [1]]);
            expect(after).toBe(1);
        });

        it('takes the rows kept with it, the whole table when they are all its rows', () => {
            const { pages, after } = layout(2, [0, 1], { before });
            expect(pages.slice(0, 2)).toEqual([[], [0, 1]]);
            expect(after).toBe(1);
        });

        it('stays where the paragraph is on its page', () => {
            expect(layout(2, [1], { before: before - 1 })).toEqual(layout(2, [], { before: before - 1 }));
        });

        // The incremental layout laid the table out for the rows kept with the paragraph after it ahead of the
        // paragraph, ignoring them, and never used that layout: it laid the table out again, slice after slice, without
        // end (the probe righe-keepnext2 of the bench).
        it('is laid out by the incremental layout as by calculate()', () => {
            layout(2, [1], { before, incremental: true });
            layout(2, [0, 1], { before, incremental: true });
            layout(2, [1], { before: before - 1, incremental: true });
        });
    });

    it('does nothing in a document that is not Word', () => {
        const last = lastOfFirstPage(rowsByPage(40, [], { flavor: DocumentFlavor.MODERN }));
        expect(rowsByPage(40, [last], { flavor: DocumentFlavor.MODERN })).toEqual(rowsByPage(40, [], { flavor: DocumentFlavor.MODERN }));
    });
});
