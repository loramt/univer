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
    LocaleService,
    LocaleType,
    ObjectRelativeFromH,
    ObjectRelativeFromV,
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
import type { IDocumentLayoutMap } from '../layout-map';
import { DocumentViewModel } from '../../view-model/document-view-model';
import { DocumentSkeleton } from '../doc-skeleton';
import { FontCache } from '../shaping-engine/font-cache';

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

describe('layout map: a start between two rows of a table', () => {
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

    const skeletonOf = (snapshot: IDocumentData) =>
        DocumentSkeleton.create(new DocumentViewModel(new DocumentDataModel(structuredClone(snapshot))), locale, { isolateIncrementalPublications: false });

    function run(skeleton: DocumentSkeleton, generation: number) {
        let progress = skeleton.stepLayoutFromMap(generation, 0);
        for (let slice = 0; slice < 10_000 && !progress.done; slice++) {
            progress = skeleton.stepLayoutFromMap(generation, 0);
        }
        return progress;
    }

    for (const [name, snapshot] of [
        ['rows of one line', document(60, () => 1)],
        ['rows of several lines that do not split', document(30, (row) => 1 + (row % 4), 0, true)],
        ['rows of several lines that split', document(30, (row) => 1 + (row % 4))],
        ['repeated header rows', document(50, (row) => 1 + (row % 2), 2)],
    ] as const) {
        it(`lays out every page of a table of ${name} from the map as calculate() does`, () => {
            const whole = skeletonOf(snapshot);
            whole.calculate();
            const pages = whole.getSkeletonData()!.pages;
            const map = JSON.parse(JSON.stringify(whole.getLayoutMap())) as IDocumentLayoutMap;
            expect(pages.length).toBeGreaterThan(3);
            // the pages that go on with the table from a row the page before does not reach start there; rows that split
            // across pages leave none
            expect(map.pages.some((page) => page.start?.tableRow != null)).toBe(name !== 'rows of several lines that split');
            for (let index = 0; index < map.pageCount; index++) {
                const skeleton = skeletonOf(snapshot);
                const progress = run(skeleton, skeleton.startLayoutFromMap(map, index)!);
                expect(progress.mismatch).toBeNull();
                expect(normalize(skeleton.getSkeletonData()!.pages[index])).toEqual(normalize(pages[index]));
                skeleton.dispose();
            }
            whole.dispose();
        });
    }

    it('gives after the incremental layout the map of calculate(), with the lists of the cells counted as calculate() counts them', () => {
        // The incremental layout lays the slices of a table out apart and went back to the counters of the lists from
        // before them: the counters it wrote down for the blocks after the table were not those of calculate().
        const snapshot = document(30, (row) => 1 + (row % 3), 0, false, true);
        const whole = skeletonOf(snapshot);
        whole.calculate();
        const steps = skeletonOf(snapshot);
        const generation = steps.startIncrementalLayout({ reason: 'initial' });
        for (let slice = 0; slice < 10_000 && !steps.stepIncrementalLayout(generation, 0, 1).complete; slice++) {
            // one block a slice
        }
        expect(normalize(steps.getSkeletonData()!.pages)).toEqual(normalize(whole.getSkeletonData()!.pages));
        expect(steps.getLayoutMap()).toEqual(whole.getLayoutMap());
        whole.dispose();
        steps.dispose();
    });

    it('goes on to the following pages without starting again, and keeps the pages laid out', () => {
        const base = document(1, () => 1);
        const text = Array.from({ length: 80 }, (_, line) => `line ${line}${P}`).join('');
        const dataStream = `${text}${T.SECTION_BREAK}`;
        const snapshot: IDocumentData = {
            ...base,
            body: {
                dataStream,
                paragraphs: Array.from(dataStream).flatMap((token, startIndex) => token === P
                    ? [{ startIndex, paragraphId: `p-${startIndex}`, paragraphStyle: { lineSpacing: 16, spacingRule: SpacingRule.EXACT, snapToGrid: BooleanNumber.FALSE } }]
                    : []),
                sectionBreaks: [{ startIndex: dataStream.length - 1, sectionId: 's' }],
            },
            tableSource: {},
        };
        const whole = skeletonOf(snapshot);
        whole.calculate();
        const pages = whole.getSkeletonData()!.pages;
        const map = JSON.parse(JSON.stringify(whole.getLayoutMap())) as IDocumentLayoutMap;
        const skeleton = skeletonOf(snapshot);
        const first = skeleton.startLayoutFromMap(map, 1)!;
        expect(run(skeleton, first).mismatch).toBeNull();
        // the next page: the same layout goes on
        expect(skeleton.startLayoutFromMap(map, 2)).toBe(first);
        expect(run(skeleton, first).lastPageIndex).toBeGreaterThanOrEqual(2);
        // a page laid out already: nothing to lay out
        const again = skeleton.startLayoutFromMap(map, 1)!;
        expect(run(skeleton, again).mismatch).toBeNull();
        // the last page: from the clean start nearest before it; the pages laid out before stay
        const last = skeleton.startLayoutFromMap(map, map.pageCount - 1)!;
        expect(run(skeleton, last).mismatch).toBeNull();
        const data = skeleton.getSkeletonData()!;
        for (const index of [1, 2, map.pageCount - 1]) {
            expect(data.pages[index].isLayoutPlaceholder).toBeFalsy();
            expect(normalize(data.pages[index])).toEqual(normalize(pages[index]));
        }
        skeleton.dispose();
        whole.dispose();
    });
});
