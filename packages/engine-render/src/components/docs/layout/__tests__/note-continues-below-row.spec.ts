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
import { createParagraphLayoutTestBed } from '../block/paragraph/__tests__/create-paragraph-layout-test-bed';
import { DocumentSkeleton } from '../doc-skeleton';
import { FontCache } from '../shaping-engine/font-cache';
import { clearFontCreateConfigCache } from '../tools';

const T = DataStreamTreeTokenType;
const P = T.PARAGRAPH;

/**
 * Ten lines of text 16 high, then a table of four rows of one column, each row four lines 16 high, the second row with
 * the reference of a note of 80 lines 12 high in its line `line`, on a page 600 high with margins of 20. Returns, on the
 * first page, the bottom of the table and the top of its notes, in the coordinates of the page.
 */
function rowWithLongNote(line: number) {
    vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
        font: '',
        measureText(this: CanvasRenderingContext2D, value: string) {
            const match = this.font.match(/([\d.]+)(pt|px)/);
            const ratio = (match ? Number(match[1]) * (match[2] === 'px' ? 0.75 : 1) : 11) / 11;
            return { width: value.length * 4 * ratio, fontBoundingBoxAscent: 8 * ratio, fontBoundingBoxDescent: 2 * ratio, actualBoundingBoxAscent: 8 * ratio, actualBoundingBoxDescent: 2 * ratio };
        },
    } as unknown as CanvasRenderingContext2D);
    Reflect.set(FontCache, '_context', null);
    FontCache.invalidateMetrics(() => true);
    clearFontCreateConfigCache();
    const cell = (content: string) => `${T.TABLE_CELL_START}${content}${T.SECTION_BREAK}${T.TABLE_CELL_END}`;
    const rows = Array.from({ length: 4 }, (_, row) => `${T.TABLE_ROW_START}${cell(Array.from({ length: 4 }, (_, k) => `R${row}L${k}${row === 1 && k === line ? '￼' : ''}${P}`).join(''))}${T.TABLE_ROW_END}`).join('');
    const table = `${T.TABLE_START}${rows}${T.TABLE_END}`;
    const content = `${Array.from({ length: 10 }, (_, i) => `F${i}${P}`).join('')}${table}Z9${P}`;
    const dataStream = `${content}${T.SECTION_BREAK}`;
    const reference = dataStream.indexOf('￼');
    const noteStream = `${Array.from({ length: 80 }, (_, i) => `Nota ${i}${P}`).join('')}\n`;
    const exact = (height: number) => ({ lineSpacing: height, spacingRule: SpacingRule.EXACT, snapToGrid: BooleanNumber.FALSE });
    const margin = { start: { v: 0 }, end: { v: 0 }, top: { v: 0 }, bottom: { v: 0 } };
    const bed = createParagraphLayoutTestBed(content, {
        documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, textStyle: { ff: 'Arial', fs: 11 }, pageSize: { width: 400, height: 600 }, marginTop: 20, marginBottom: 20, marginLeft: 20, marginRight: 20 },
        body: {
            dataStream,
            paragraphs: Array.from(dataStream).flatMap((token, startIndex) => token === P ? [{ startIndex, paragraphId: `p-${startIndex}`, paragraphStyle: exact(16) }] : []),
            sectionBreaks: Array.from(dataStream).flatMap((token, startIndex) => token === T.SECTION_BREAK ? [{ startIndex, sectionId: `s-${startIndex}` }] : []),
            tables: [{ tableId: 'table', startIndex: content.indexOf(table), endIndex: content.indexOf(table) + table.length }],
            customRanges: [{ rangeId: 'reference', rangeType: CustomRangeType.FOOTNOTE, startIndex: reference, endIndex: reference, wholeEntity: true, properties: { noteId: 'note' } }],
        },
        tableSource: {
            table: {
                tableId: 'table',
                align: TableAlignmentType.START,
                indent: { v: 0 },
                textWrap: TableTextWrapType.NONE,
                position: { positionH: { relativeFrom: ObjectRelativeFromH.PAGE }, positionV: { relativeFrom: ObjectRelativeFromV.PAGE } },
                dist: { distT: 0, distB: 0, distL: 0, distR: 0 },
                size: { type: TableSizeType.SPECIFIED, width: { v: 300 } },
                layout: TableLayoutType.FIXED,
                cellMargin: margin,
                tableColumns: [{ size: { type: TableSizeType.SPECIFIED, width: { v: 300 } } }],
                tableRows: Array.from({ length: 4 }, () => ({ cantSplit: BooleanNumber.FALSE, trHeight: { hRule: TableRowHeightRule.AUTO, val: { v: 0 } }, tableCells: [{ margin }] })),
            } as unknown as ITable,
        },
        notes: {
            note: { type: 'footnote' as const, noteId: 'note', body: {
                dataStream: noteStream,
                paragraphs: [...noteStream.matchAll(/\r/g)].map((match, k) => ({ paragraphId: `n-${k}`, startIndex: match.index!, paragraphStyle: exact(12) })),
                sectionBreaks: [{ sectionId: 'note-section', startIndex: noteStream.length - 1 }],
            } } as IDocumentNote,
        },
    });
    const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
    try {
        skeleton.calculate();
        const page = skeleton.getSkeletonData()!.pages[0];
        const tableBottom = Math.max(...[...page.skeTables.values()].map((part) => page.marginTop + part.top + part.height));
        const separator = (page.noteDecorations ?? []).map((decoration) => decoration.top);
        return { tableBottom, separatorTop: Math.min(...separator) };
    } finally {
        skeleton.dispose();
        bed.viewModel.dispose();
        bed.dataModel.dispose();
    }
}

describe('a long note of a row that ends its part', () => {
    afterEach(() => vi.restoreAllMocks());

    // A note that continues on the next page ends the body with the line of its reference, and Word starts it right
    // below the body: the row of the reference splits after that line, and the note fills the page below it. The notes
    // were laid out below the whole table before the row split, and kept that height: the note started far below the
    // body, with fewer lines (the verifier's probes v9-r2-riga-20-0-60, -20-2-60 and -20-5-60, R2b of the ninth check:
    // 190 pt below, and a page more).
    // The notes sit at the bottom of the page and their lines are 12 high: the note fills the room below the body when
    // it starts there by less than one of its lines.
    it.each([0, 2])('starts right below the part of the row when the reference is in its line %i', (line) => {
        const { tableBottom, separatorTop } = rowWithLongNote(line);
        expect(separatorTop - tableBottom).toBeGreaterThanOrEqual(-1e-6);
        expect(separatorTop - tableBottom).toBeLessThan(12);
    });
});
