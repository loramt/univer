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

import type { IDocumentNote, ITable } from '@univerjs/core';
import {
    BooleanNumber,
    CustomRangeType,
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
import { createParagraphLayoutTestBed } from '../block/paragraph/__tests__/create-paragraph-layout-test-bed';
import { DocumentSkeleton } from '../doc-skeleton';
import { FontCache } from '../shaping-engine/font-cache';

const T = DataStreamTreeTokenType;
const P = T.PARAGRAPH;
const EXACT = { lineSpacing: 16, spacingRule: SpacingRule.EXACT, snapToGrid: BooleanNumber.FALSE };
const margin = { start: { v: 4 }, end: { v: 4 }, top: { v: 0 }, bottom: { v: 0 } };

function table(tableId: string, width: number, rows: number): ITable {
    return {
        tableId,
        align: TableAlignmentType.START,
        indent: { v: 0 },
        textWrap: TableTextWrapType.NONE,
        position: { positionH: { relativeFrom: ObjectRelativeFromH.PAGE }, positionV: { relativeFrom: ObjectRelativeFromV.PAGE } },
        dist: { distT: 0, distB: 0, distL: 0, distR: 0 },
        size: { type: TableSizeType.SPECIFIED, width: { v: width } },
        layout: TableLayoutType.FIXED,
        cellMargin: margin,
        tableColumns: [{ size: { type: TableSizeType.SPECIFIED, width: { v: width } } }],
        tableRows: Array.from({ length: rows }, () => ({
            cantSplit: BooleanNumber.FALSE,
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

interface ITables {
    text: string;
    tables: Array<{ tableId: string; startIndex: number; endIndex: number }>;
}

/** A table of one cell that holds `filler` paragraphs, then `child`, then a paragraph. */
function wrap(tableId: string, child: ITables, filler: number): ITables {
    const before = `${T.TABLE_START}${T.TABLE_ROW_START}${T.TABLE_CELL_START}${Array.from({ length: filler }, (_, i) => `F${i}${P}`).join('')}`;
    const text = `${before}${child.text}Z${P}${T.SECTION_BREAK}${T.TABLE_CELL_END}${T.TABLE_ROW_END}${T.TABLE_END}`;
    return {
        text,
        tables: [
            { tableId, startIndex: 0, endIndex: text.length },
            ...child.tables.map((item) => ({ ...item, startIndex: item.startIndex + before.length, endIndex: item.endIndex + before.length })),
        ],
    };
}

/**
 * `levels` tables inside each other, the table of the body the first, the innermost of `rows` rows of a line of 16 px,
 * on pages 444 high with margins of 20 (a body of 404): `before` paragraphs of the body before the table of the body,
 * and `filler` paragraphs in its cell before the table it holds. With `firstHeaderLines`, the first page has a header of
 * that many lines and the others one of a line; the rows of `notes` have a reference to a note of three lines of 16.
 */
function deepTables(levels: number, rows: number, before: number, filler: number, firstHeaderLines?: number, notes: number[] = []) {
    Reflect.set(FontCache, '_context', null);
    FontCache.invalidateMetrics(() => true);
    vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
        font: '',
        measureText(this: CanvasRenderingContext2D, value: string) {
            return { width: value.length * 4, fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2, actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2 };
        },
    } as unknown as CanvasRenderingContext2D);
    const cell = (content: string) => `${T.TABLE_CELL_START}${content}${T.SECTION_BREAK}${T.TABLE_CELL_END}`;
    const innermost = `${T.TABLE_START}${Array.from({ length: rows }, (_, row) => `${T.TABLE_ROW_START}${cell(`R${row}${notes.includes(row) ? '￼' : ''}${P}`)}${T.TABLE_ROW_END}`).join('')}${T.TABLE_END}`;
    let tables: ITables = { text: innermost, tables: [{ tableId: 'innermost', startIndex: 0, endIndex: innermost.length }] };
    for (let level = levels - 1; level >= 1; level--) {
        tables = wrap(`level-${level}`, tables, level === 1 ? filler : 0);
    }
    const prefix = Array.from({ length: before }, (_, i) => `B${i}${P}`).join('');
    const content = `${prefix}${tables.text}Dopo${P}`;
    const dataStream = `${content}${T.SECTION_BREAK}`;
    const widths = new Map(Array.from({ length: levels }, (_, index) => [index === levels - 1 ? 'innermost' : `level-${index + 1}`, 500 - 10 * index]));
    const noteStream = `${Array.from({ length: 3 }, (_, i) => `Nota riga ${i + 1}${P}`).join('')}\n`;
    const marks = [...dataStream.matchAll(/￼/g)].map((match, index) => ({ index: match.index!, id: `note-${index}` }));
    return createParagraphLayoutTestBed(content.slice(0, -1), {
        body: {
            dataStream,
            paragraphs: Array.from(dataStream).flatMap((token, startIndex) => token === P ? [{ startIndex, paragraphId: `p-${startIndex}`, paragraphStyle: EXACT }] : []),
            sectionBreaks: Array.from(dataStream).flatMap((token, startIndex) => token === T.SECTION_BREAK
                ? [{ startIndex, sectionId: `s-${startIndex}`, ...(startIndex === dataStream.length - 1 && firstHeaderLines ? { useFirstPageHeaderFooter: BooleanNumber.TRUE } : {}) }]
                : []),
            tables: tables.tables.map((item) => ({ ...item, startIndex: item.startIndex + prefix.length, endIndex: item.endIndex + prefix.length })),
            customRanges: marks.map(({ index, id }) => ({ rangeId: `ref-${id}`, rangeType: CustomRangeType.FOOTNOTE, startIndex: index, endIndex: index, wholeEntity: true, properties: { noteId: id } })),
        },
        tableSource: Object.fromEntries([...widths].map(([tableId, width]) => [tableId, table(tableId, width, tableId === 'innermost' ? rows : 1)])),
        documentStyle: {
            documentFlavor: DocumentFlavor.TRADITIONAL,
            textStyle: { ff: 'Arial', fs: 11 },
            pageSize: { width: 600, height: 444 },
            marginLeft: 20,
            marginRight: 20,
            marginTop: 20,
            marginBottom: 20,
            ...(firstHeaderLines ? { marginHeader: 4, useFirstPageHeaderFooter: BooleanNumber.TRUE, firstPageHeaderId: 'first', defaultHeaderId: 'regular' } : {}),
        },
        ...(firstHeaderLines ? { headers: { first: { headerId: 'first', body: headerStory(firstHeaderLines) }, regular: { headerId: 'regular', body: headerStory(1) } } } : {}),
        notes: Object.fromEntries(marks.map(({ id }) => [id, { type: 'footnote' as const, noteId: id, body: {
            dataStream: noteStream,
            paragraphs: [...noteStream.matchAll(/\r/g)].map((match, k) => ({ paragraphId: `${id}-${k}`, startIndex: match.index!, paragraphStyle: EXACT })),
            sectionBreaks: [{ sectionId: `${id}-section`, startIndex: noteStream.length - 1 }],
        } } as IDocumentNote])),
    });
}

/** The rows of the innermost table on each page, at any depth, and the room of the page's body. */
function innermostRows(pages: IDocumentSkeletonPage[]) {
    return pages.map((page) => {
        const rows = new Set<number>();
        const visit = (part: IDocumentSkeletonPage) => {
            for (const slice of part.skeTables.values()) {
                for (const row of slice.rows) {
                    if (slice.tableId.startsWith('innermost')) {
                        rows.add(row.index);
                    }
                    row.cells.forEach((cell) => cell && visit(cell));
                }
            }
        };
        visit(page);
        const notes = (page.notes ?? []).reduce((height, fragment) => height + fragment.page.height, 0);
        return { rows: [...rows], room: page.pageHeight - page.marginTop - page.marginBottom - notes };
    });
}

/**
 * The pages, between the first and the last that hold rows of the innermost table, that hold fewer of them than their
 * room has lines for, less two for the borders of the tables around them and the end of a page.
 */
function underfilledPages(pages: IDocumentSkeletonPage[]): string[] {
    const perPage = innermostRows(pages);
    const holding = perPage.flatMap((page, index) => page.rows.length > 0 ? [index] : []);
    return holding.slice(1, -1).flatMap((index) => {
        const { rows, room } = perPage[index];
        const expected = Math.floor(room / 16) - 2;
        return rows.length < expected ? [`page ${index + 1}: ${rows.length} rows in a room of ${Math.round(room)} (${expected} lines)`] : [];
    });
}

describe('a table inside tables inside a cell that started low on its page', () => {
    afterEach(() => vi.restoreAllMocks());

    // The verifier's probe v16-quadrupla-prima-alta-50 (QN of the sixteenth check): four tables inside each other, the
    // second after 50 lines of the outer cell. The row of the third held the innermost table and took, for each of its
    // later pages, the rest of the page where the second started: six rows on each page from the third, the rest empty.
    it.each([[4, 0, 20], [4, 0, 10], [3, 20, 0], [3, 10, 4], [4, 15, 5]])(
        'with %i tables, %i lines of the body before them and %i in the outer cell, fills every page between the first and the last and holds every row',
        (levels, before, filler) => {
            const bed = deepTables(levels, 120, before, filler);
            const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
            try {
                skeleton.calculate();
                const pages = skeleton.getSkeletonData()!.pages;
                expect(new Set(innermostRows(pages).flatMap((page) => page.rows)).size).toBe(120);
                expect(underfilledPages(pages)).toEqual([]);
            } finally {
                bed.viewModel.dispose();
                bed.dataModel.dispose();
            }
        }
    );

    // With notes on the second page, the row of the body takes for that page the room its notes leave and, before, the
    // height of the first page for every page after it: the first page is lower than the others, and the pages after
    // the note held only as many rows as the first.
    it.each([[4, 20], [3, 20], [2, 20]])(
        'with %i tables and %i lines in the outer cell, a first page lower than the others and a note on the second, fills the pages after the note',
        (levels, filler) => {
            const bed = deepTables(levels, 150, 0, filler, 8, [30, 40]);
            const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
            try {
                skeleton.calculate();
                const pages = skeleton.getSkeletonData()!.pages;
                expect(new Set(innermostRows(pages).flatMap((page) => page.rows)).size).toBe(150);
                expect(underfilledPages(pages)).toEqual([]);
            } finally {
                bed.viewModel.dispose();
                bed.dataModel.dispose();
            }
        }
    );
});
