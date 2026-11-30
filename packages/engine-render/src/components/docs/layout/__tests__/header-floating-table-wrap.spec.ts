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
import { createParagraphLayoutTestBed } from '../block/paragraph/__tests__/create-paragraph-layout-test-bed';
import { DocumentSkeleton } from '../doc-skeleton';
import { FontCache } from '../shaping-engine/font-cache';

const T = DataStreamTreeTokenType;
const P = T.PARAGRAPH;
const EXACT = { lineSpacing: 20, spacingRule: SpacingRule.EXACT, snapToGrid: BooleanNumber.FALSE };

/** A table of the header of one cell of 80 by 30 px, placed from the page at 200 across and 40 down, the text around. */
function headerTable(): ITable {
    const none = { v: 0 };
    return {
        tableId: 'mobile',
        align: TableAlignmentType.START,
        indent: { v: 0 },
        textWrap: TableTextWrapType.WRAP,
        overlap: BooleanNumber.FALSE,
        position: {
            positionH: { relativeFrom: ObjectRelativeFromH.PAGE, posOffset: 200 },
            positionV: { relativeFrom: ObjectRelativeFromV.PAGE, posOffset: 40 },
        },
        dist: { distT: 0, distB: 0, distL: 0, distR: 0 },
        size: { type: TableSizeType.SPECIFIED, width: { v: 80 } },
        layout: TableLayoutType.FIXED,
        cellMargin: { start: none, end: none, top: none, bottom: none },
        tableColumns: [{ size: { type: TableSizeType.SPECIFIED, width: { v: 80 } } }],
        tableRows: [{ trHeight: { hRule: TableRowHeightRule.EXACT, val: { v: 30 } }, tableCells: [{}] }],
    } as unknown as ITable;
}

/**
 * Pages of 300 by 160 px with margins of 20 and a top margin of 40: five lines of 20 px of 260 px, where a character is
 * 4 px wide. The header holds a floating table at the top right of the body, beside its first two lines, which leaves
 * them 180 px. The body has `short` paragraphs of one line, then a paragraph of `words` words of three letters with
 * widow control: sixteen words take a line, eleven one beside the table. The words of each line of the body, page by
 * page.
 */
function layout(short: number, words: number, withTable = true): number[][] {
    Reflect.set(FontCache, '_context', null);
    FontCache.invalidateMetrics(() => true);
    vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
        font: '',
        measureText(this: CanvasRenderingContext2D, value: string) {
            // 4 px a character at 11 pt, whatever size the cache measures at
            const match = /([\d.]+)(px|pt)/.exec(this.font);
            const scale = (match ? Number(match[1]) * (match[2] === 'pt' ? 4 / 3 : 1) : 11 * 4 / 3) / (11 * 4 / 3);
            return { width: value.length * 4 * scale, fontBoundingBoxAscent: 8 * scale, fontBoundingBoxDescent: 2 * scale, actualBoundingBoxAscent: 8 * scale, actualBoundingBoxDescent: 2 * scale };
        },
    } as unknown as CanvasRenderingContext2D);
    const tableText = `${T.TABLE_START}${T.TABLE_ROW_START}${T.TABLE_CELL_START}M${P}${T.SECTION_BREAK}${T.TABLE_CELL_END}${T.TABLE_ROW_END}${T.TABLE_END}`;
    const headerStream = `${withTable ? tableText : ''}${P}${T.SECTION_BREAK}`;
    const content = `${Array.from({ length: short }, (_, i) => `a${i + 1}${P}`).join('')}${Array.from({ length: words }, () => 'abc').join(' ')}${P}`;
    const dataStream = `${content}${T.SECTION_BREAK}`;
    const longParagraph = dataStream.length - 2;
    const paragraphsOf = (stream: string, prefix: string) => Array.from(stream).flatMap((token, startIndex) => token === P
        ? [{
            startIndex,
            paragraphId: `${prefix}-${startIndex}`,
            paragraphStyle: { ...EXACT, ...(startIndex === longParagraph && prefix === 'p' ? { widowControl: BooleanNumber.TRUE } : {}) },
        }]
        : []);
    const bed = createParagraphLayoutTestBed(content.slice(0, -1), {
        body: {
            dataStream,
            paragraphs: paragraphsOf(dataStream, 'p'),
            sectionBreaks: [{ startIndex: dataStream.length - 1, sectionId: 'body' }],
        },
        tableSource: withTable ? { mobile: headerTable() } : {},
        documentStyle: {
            documentFlavor: DocumentFlavor.TRADITIONAL,
            textStyle: { ff: 'Arial', fs: 11 },
            pageSize: { width: 300, height: 160 },
            marginLeft: 20,
            marginRight: 20,
            marginTop: 40,
            marginBottom: 20,
            marginHeader: 10,
            defaultHeaderId: 'header',
        },
        headers: {
            header: {
                headerId: 'header',
                body: {
                    dataStream: headerStream,
                    paragraphs: paragraphsOf(headerStream, 'h'),
                    sectionBreaks: Array.from(headerStream).flatMap((token, startIndex) => token === T.SECTION_BREAK ? [{ startIndex, sectionId: `h-${startIndex}` }] : []),
                    ...(withTable ? { tables: [{ tableId: 'mobile', startIndex: 0, endIndex: tableText.length }] } : {}),
                },
            },
        },
    });
    const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
    try {
        skeleton.calculate();
        return skeleton.getSkeletonData()!.pages.map((page: IDocumentSkeletonPage) =>
            page.sections.flatMap((section) => section.columns.flatMap((column) => column.lines
                .filter((line) => line.paragraphIndex === longParagraph)
                .map((line) => line.divides.flatMap((divide) => divide.glyphGroup.map((glyph) => glyph.content)).join('').split(/[ \r]/).filter((word) => word === 'abc').length))));
    } finally {
        skeleton.dispose();
        bed.viewModel.dispose();
        bed.dataModel.dispose();
    }
}

describe('the body around a floating table of the header, where pagination moves a paragraph', () => {
    afterEach(() => vi.restoreAllMocks());

    it('lays out again on the next page a paragraph whose first line widow control takes there', () => {
        // four short paragraphs leave the long one's first line alone at the foot of the first page: Word takes the
        // paragraph to the next page and lays it out there, beside the table (the verifier's v10-ab-tabella-mobile)
        expect(layout(4, 40)).toEqual([[], [11, 11, 16, 2]]);
    });

    it('counts the widow at the width of the page where the paragraph breaks', () => {
        // two lines fit at the foot of the first page; the last twelve words take two lines beside the table, but are
        // one line across the column: a widow, and the paragraph of three lines moves whole, as Word does
        expect(layout(3, 44)).toEqual([[], [11, 11, 16, 6]]);
        // without the table the twelve words are one line on the next page: the paragraph of three lines moves whole
        expect(layout(3, 44, false)).toEqual([[], [16, 16, 12]]);
    });
});
