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

function table(tableId: string, rows: Array<{ cantSplit: boolean }>): ITable {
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
        tableRows: rows.map(({ cantSplit }) => ({
            cantSplit: cantSplit ? BooleanNumber.TRUE : BooleanNumber.FALSE,
            trHeight: { hRule: TableRowHeightRule.AUTO, val: { v: 0 } },
            tableCells: [{ margin }],
        })),
    } as unknown as ITable;
}

/**
 * A page of 404 for the body, and in it a table whose only cell holds `filler` lines of 16 and a table whose first
 * row cannot split and holds five lines, itself in the only cell of a middle table when `double`, as in the verifier's
 * probe v8-doppia-60; the pages of the body the parts of that row are on.
 */
function layout(filler: number, flavor: DocumentFlavor, double = false) {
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
    const inner = `${T.TABLE_START}${row(['L0', 'L1', 'L2', 'L3', 'L4'].map((line) => `${line}${P}`).join(''))}${row(`R1${P}`)}${T.TABLE_END}`;
    const fill = Array.from({ length: filler }, (_, index) => `F${index}${P}`).join('');
    const outerStart = 0;
    const middleStart = outerStart + 3 + fill.length;
    const middle = `${T.TABLE_START}${T.TABLE_ROW_START}${T.TABLE_CELL_START}${inner}Z7${P}${T.SECTION_BREAK}${T.TABLE_CELL_END}${T.TABLE_ROW_END}${T.TABLE_END}`;
    const innerStart = double ? middleStart + 3 : middleStart;
    const nested = double ? `${middle}Z8${P}` : `${inner}${P}`;
    const outer = `${T.TABLE_START}${T.TABLE_ROW_START}${T.TABLE_CELL_START}${fill}${nested}${T.SECTION_BREAK}${T.TABLE_CELL_END}${T.TABLE_ROW_END}${T.TABLE_END}`;
    const content = `${outer}Dopo${P}`;
    const dataStream = `${content}${T.SECTION_BREAK}`;
    const bed = createParagraphLayoutTestBed(content.slice(0, -1), {
        body: {
            dataStream,
            paragraphs: Array.from(dataStream).flatMap((token, startIndex) => token === P
                ? [{ startIndex, paragraphId: `p-${startIndex}`, paragraphStyle: { lineSpacing: 16, spacingRule: SpacingRule.EXACT, snapToGrid: BooleanNumber.FALSE } }]
                : []),
            sectionBreaks: Array.from(dataStream).flatMap((token, startIndex) => token === T.SECTION_BREAK ? [{ startIndex, sectionId: `s-${startIndex}` }] : []),
            tables: [
                { tableId: 'outer', startIndex: outerStart, endIndex: outerStart + outer.length },
                ...(double ? [{ tableId: 'middle', startIndex: middleStart, endIndex: middleStart + middle.length }] : []),
                { tableId: 'inner', startIndex: innerStart, endIndex: innerStart + inner.length },
            ],
        },
        tableSource: {
            outer: table('outer', [{ cantSplit: false }]),
            middle: table('middle', [{ cantSplit: false }]),
            inner: table('inner', [{ cantSplit: true }, { cantSplit: false }]),
        },
        documentStyle: { documentFlavor: flavor, textStyle: { ff: 'Arial', fs: 11 }, pageSize: { width: 600, height: 444 }, marginLeft: 20, marginRight: 20, marginTop: 20, marginBottom: 20 },
    });
    const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
    try {
        skeleton.calculate();
        const pages = skeleton.getSkeletonData()!.pages;
        // the parts of the first row of the inner table, by the page of the body they are on
        const parts: number[] = [];
        const visit = (tables: Map<string, IDocumentSkeletonTable> | undefined, page: number) => {
            for (const slice of tables?.values() ?? []) {
                slice.rows.forEach((item: IDocumentSkeletonRow) => {
                    if (slice.tableId.startsWith('inner') && item.index === 0) {
                        parts.push(page);
                    }
                    item.cells.forEach((cellPage: IDocumentSkeletonPage) => visit(cellPage.skeTables, page));
                });
            }
        };
        pages.forEach((page, index) => visit(page.skeTables, index + 1));
        return { pages: pages.length, parts };
    } finally {
        bed.viewModel.dispose();
        bed.dataModel.dispose();
    }
}

describe('a row that cannot split, in a table inside a cell, at the foot of the page', () => {
    afterEach(() => vi.restoreAllMocks());

    // 22 lines of 16 leave less than the 80 of the row: Word moves it whole to the next page (B2: the engine measured
    // it against what was left of the cell's page and laid one line of it on each page).
    it('goes whole to the next page in a Word document', () => {
        expect(layout(22, DocumentFlavor.TRADITIONAL)).toEqual({ pages: 2, parts: [2] });
    });

    it('stays whole on its page when it fits', () => {
        expect(layout(10, DocumentFlavor.TRADITIONAL)).toEqual({ pages: 1, parts: [1] });
    });

    it('goes whole to the next page also in a table inside a table inside a cell', () => {
        expect(layout(22, DocumentFlavor.TRADITIONAL, true)).toEqual({ pages: 2, parts: [2] });
    });
});
