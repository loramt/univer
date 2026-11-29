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
import type { IDocumentSkeletonPage, IDocumentSkeletonRow, IDocumentSkeletonTable } from '../../../../basics/i-document-skeleton-cached';
import { createParagraphLayoutTestBed } from '../block/paragraph/__tests__/create-paragraph-layout-test-bed';
import { DocumentSkeleton } from '../doc-skeleton';
import { FontCache } from '../shaping-engine/font-cache';

const T = DataStreamTreeTokenType;
const P = T.PARAGRAPH;
const margin = { start: { v: 4 }, end: { v: 4 }, top: { v: 0 }, bottom: { v: 0 } };
const EXACT = { lineSpacing: 16, spacingRule: SpacingRule.EXACT, snapToGrid: BooleanNumber.FALSE };

function table(tableId: string, rows: number, cantSplit: boolean): ITable {
    return {
        tableId,
        align: TableAlignmentType.START,
        indent: { v: 0 },
        textWrap: TableTextWrapType.NONE,
        position: { positionH: { relativeFrom: ObjectRelativeFromH.PAGE }, positionV: { relativeFrom: ObjectRelativeFromV.PAGE } },
        dist: { distT: 0, distB: 0, distL: 0, distR: 0 },
        size: { type: TableSizeType.SPECIFIED, width: { v: 400 } },
        layout: TableLayoutType.FIXED,
        cellMargin: margin,
        tableColumns: [{ size: { type: TableSizeType.SPECIFIED, width: { v: 400 } } }],
        tableRows: Array.from({ length: rows }, () => ({
            cantSplit: cantSplit ? BooleanNumber.TRUE : BooleanNumber.FALSE,
            trHeight: { hRule: TableRowHeightRule.AUTO, val: { v: 0 } },
            tableCells: [{ margin }],
        })),
    } as unknown as ITable;
}

/** The body of a header of `lines` lines of 16 px. */
function headerStory(lines: number) {
    const dataStream = `${Array.from({ length: lines }, (_, i) => `H${i + 1}${P}`).join('')}${T.SECTION_BREAK}`;
    return {
        dataStream,
        paragraphs: [...dataStream.matchAll(/\r/g)].map((match, k) => ({ paragraphId: `h-${lines}-${k}`, startIndex: match.index!, paragraphStyle: EXACT })),
        sectionBreaks: [{ sectionId: `h-${lines}-section`, startIndex: dataStream.length - 1 }],
    };
}

/**
 * A table of the body whose only row holds a table of `rows` rows that cannot split, of three lines of 16 each, on
 * pages of 444 with margins of 20: the first page has a header of `first` lines of 16, the others one of `others`
 * lines, or the even ones one of `even` (the verifier's probes v15-b2-prima-bassa and v15-b2-pari-dispari, B2M of the
 * fifteenth check). For each page of the body: the room of its body and the bottoms of the slices of the tables on it;
 * and the rows of the inner table that the layout holds.
 */
function layout(first: number, others: number, even?: number, rows = 30) {
    Reflect.set(FontCache, '_context', null);
    FontCache.invalidateMetrics(() => true);
    vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
        font: '',
        measureText(this: CanvasRenderingContext2D, value: string) {
            return { width: value.length * 4, fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2, actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2 };
        },
    } as unknown as CanvasRenderingContext2D);
    const cell = (content: string) => `${T.TABLE_CELL_START}${content}${T.SECTION_BREAK}${T.TABLE_CELL_END}`;
    const row = (content: string) => `${T.TABLE_ROW_START}${cell(content)}${T.TABLE_ROW_END}`;
    const inner = `${T.TABLE_START}${Array.from({ length: rows }, (_, r) => row(`R${r}-1${P}R${r}-2${P}R${r}-3${P}`)).join('')}${T.TABLE_END}`;
    const outer = `${T.TABLE_START}${T.TABLE_ROW_START}${T.TABLE_CELL_START}${inner}Z${P}${T.SECTION_BREAK}${T.TABLE_CELL_END}${T.TABLE_ROW_END}${T.TABLE_END}`;
    const content = `${outer}Dopo${P}`;
    const dataStream = `${content}${T.SECTION_BREAK}`;
    const bed = createParagraphLayoutTestBed(content.slice(0, -1), {
        body: {
            dataStream,
            paragraphs: Array.from(dataStream).flatMap((token, startIndex) => token === P ? [{ startIndex, paragraphId: `p-${startIndex}`, paragraphStyle: EXACT }] : []),
            // the section of the body (its last break) has a first page of its own
            sectionBreaks: Array.from(dataStream).flatMap((token, startIndex) => token === T.SECTION_BREAK
                ? [{ startIndex, sectionId: `s-${startIndex}`, ...(startIndex === dataStream.length - 1 && even == null ? { useFirstPageHeaderFooter: BooleanNumber.TRUE } : {}) }]
                : []),
            tables: [
                { tableId: 'outer', startIndex: 0, endIndex: outer.length },
                { tableId: 'inner', startIndex: 3, endIndex: 3 + inner.length },
            ],
        },
        tableSource: { outer: table('outer', 1, false), inner: table('inner', rows, true) },
        documentStyle: {
            documentFlavor: DocumentFlavor.TRADITIONAL,
            textStyle: { ff: 'Arial', fs: 11 },
            pageSize: { width: 600, height: 444 },
            marginLeft: 20,
            marginRight: 20,
            marginTop: 20,
            marginBottom: 20,
            marginHeader: 4,
            ...(even == null
                ? { useFirstPageHeaderFooter: BooleanNumber.TRUE, firstPageHeaderId: 'first', defaultHeaderId: 'others' }
                : { evenAndOddHeaders: BooleanNumber.TRUE, defaultHeaderId: 'others', evenPageHeaderId: 'even' }),
        },
        headers: {
            first: { headerId: 'first', body: headerStory(first) },
            others: { headerId: 'others', body: headerStory(others) },
            ...(even == null ? {} : { even: { headerId: 'even', body: headerStory(even) } }),
        },
    });
    const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
    try {
        skeleton.calculate();
        const pages = skeleton.getSkeletonData()!.pages;
        const held = new Set<number>();
        const visit = (tables: Map<string, IDocumentSkeletonTable> | undefined) => {
            for (const slice of tables?.values() ?? []) {
                slice.rows.forEach((item: IDocumentSkeletonRow) => {
                    if (slice.tableId.startsWith('inner')) {
                        held.add(item.index);
                    }
                    item.cells.forEach((cellPage: IDocumentSkeletonPage) => visit(cellPage.skeTables));
                });
            }
        };
        pages.forEach((page) => visit(page.skeTables));
        const out = pages.map((page) => ({
            room: Math.round((page.pageHeight - page.marginTop - page.marginBottom) * 100) / 100,
            bottoms: [...page.skeTables.values()].map((slice) => Math.round((slice.top + slice.height) * 100) / 100),
        }));
        return { pages: out, held: held.size };
    } finally {
        bed.viewModel.dispose();
        bed.dataModel.dispose();
    }
}

describe('a table of the body whose pages after the first are lower or higher than it', () => {
    afterEach(() => vi.restoreAllMocks());

    it.each([[1, 8], [8, 1], [1, 1]])('with a first header of %i lines and the others of %i, no slice passes the room of its page and every row is there', (first, others) => {
        const { pages, held } = layout(first, others);
        expect(held).toBe(30);
        expect(pages.flatMap((page, index) => page.bottoms.filter((bottom) => bottom > page.room + 0.01).map((bottom) => `page ${index + 1}: ${bottom} in ${page.room}`))).toEqual([]);
    });

    it.each([[1, 8], [8, 1]])('with odd headers of %i lines and even ones of %i, no slice passes the room of its page and every row is there', (odd, even) => {
        const { pages, held } = layout(odd, odd, even);
        expect(held).toBe(30);
        expect(pages.flatMap((page, index) => page.bottoms.filter((bottom) => bottom > page.room + 0.01).map((bottom) => `page ${index + 1}: ${bottom} in ${page.room}`))).toEqual([]);
    });
});
