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

/**
 * A table of one row and one cell, with borders `borderWidth` wide and no cell margins, holding 40 paragraphs of one
 * line 15.88 high, on pages whose body is 160 high. A part of the row has the body less the borders it adds below and
 * above its row, and its cell the part less its own borders: 160 - 2 x borderWidth for its lines, which holds nine
 * lines (142.92) and not ten (158.8). With `note`, the 23rd line, on the third page, holds the reference of a note of
 * six lines. Returns the lines of the row on each page.
 */
function rowOfLines(note: boolean, borderWidth: number) {
    Reflect.set(FontCache, '_context', null);
    FontCache.invalidateMetrics(() => true);
    vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
        font: '',
        measureText(this: CanvasRenderingContext2D, value: string) {
            // 4 px a character and a box 10 high at 11 pt, in proportion at the size the font cache measures with
            const match = this.font.match(/([\d.]+)(pt|px)/);
            const ratio = (match ? Number(match[1]) * (match[2] === 'px' ? 0.75 : 1) : 11) / 11;
            return { width: value.length * 4 * ratio, fontBoundingBoxAscent: 8 * ratio, fontBoundingBoxDescent: 2 * ratio, actualBoundingBoxAscent: 8 * ratio, actualBoundingBoxDescent: 2 * ratio };
        },
    } as unknown as CanvasRenderingContext2D);
    const content = Array.from({ length: 40 }, (_, index) => `Riga ${index}${note && index === 22 ? '￼' : ''}${P}`).join('');
    const table = `${T.TABLE_START}${T.TABLE_ROW_START}${T.TABLE_CELL_START}${content}${T.SECTION_BREAK}${T.TABLE_CELL_END}${T.TABLE_ROW_END}${T.TABLE_END}`;
    const dataStream = `${table}${P}${T.SECTION_BREAK}`;
    const margin = { start: { v: 0 }, end: { v: 0 }, top: { v: 0 }, bottom: { v: 0 } };
    const border = { color: { rgb: '#000000' }, width: { v: borderWidth } };
    const marks = [...dataStream.matchAll(/￼/g)].map((match, index) => ({ index: match.index!, id: `note-${index}` }));
    const noteStream = `${Array.from({ length: 6 }, (_, index) => `Nota riga ${index + 1}${P}`).join('')}\n`;
    const bed = createParagraphLayoutTestBed(table, {
        body: {
            dataStream,
            paragraphs: Array.from(dataStream).flatMap((token, startIndex) => token === P ? [{ startIndex, paragraphId: `p-${startIndex}`, paragraphStyle: { lineSpacing: 15.88, spacingRule: SpacingRule.EXACT, snapToGrid: BooleanNumber.FALSE } }] : []),
            sectionBreaks: Array.from(dataStream).flatMap((token, startIndex) => token === T.SECTION_BREAK ? [{ startIndex, sectionId: `s-${startIndex}` }] : []),
            tables: [{ tableId: 'table', startIndex: 0, endIndex: table.length }],
            customRanges: marks.map(({ index, id }) => ({ rangeId: `ref-${id}`, rangeType: CustomRangeType.FOOTNOTE, startIndex: index, endIndex: index, wholeEntity: true, properties: { noteId: id } })),
        },
        tableSource: {
            table: {
                tableId: 'table',
                align: TableAlignmentType.START,
                indent: { v: 0 },
                textWrap: TableTextWrapType.NONE,
                position: { positionH: { relativeFrom: ObjectRelativeFromH.PAGE }, positionV: { relativeFrom: ObjectRelativeFromV.PAGE } },
                dist: { distT: 0, distB: 0, distL: 0, distR: 0 },
                size: { type: TableSizeType.SPECIFIED, width: { v: 160 } },
                layout: TableLayoutType.FIXED,
                cellMargin: margin,
                tableColumns: [{ size: { type: TableSizeType.SPECIFIED, width: { v: 160 } } }],
                tableRows: [{
                    cantSplit: BooleanNumber.FALSE,
                    trHeight: { hRule: TableRowHeightRule.AUTO, val: { v: 0 } },
                    tableCells: [{ margin, borderTop: border, borderBottom: border, borderLeft: border, borderRight: border }],
                }],
            } as unknown as ITable,
        },
        documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, textStyle: { ff: 'Arial', fs: 11 }, pageSize: { width: 200, height: 200 }, marginTop: 20, marginBottom: 20, marginLeft: 20, marginRight: 20 },
        notes: Object.fromEntries(marks.map(({ id }) => [id, { type: 'footnote' as const, noteId: id, body: {
            dataStream: noteStream,
            paragraphs: [...noteStream.matchAll(/\r/g)].map((match, k) => ({ paragraphId: `${id}-${k}`, startIndex: match.index! })),
            sectionBreaks: [{ sectionId: `${id}-section`, startIndex: noteStream.length - 1 }],
        } } as IDocumentNote])),
    });
    const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
    try {
        skeleton.calculate();
        const pages = skeleton.getSkeletonData()!.pages;
        return pages.map((page: IDocumentSkeletonPage) => [...page.skeTables.values()]
            .flatMap((part) => part.rows.flatMap((row) => row.cells))
            .reduce((sum, cell) => sum + cell.sections.flatMap((section) => section.columns.flatMap((column) => column.lines)).length, 0));
    } finally {
        skeleton.dispose();
        bed.viewModel.dispose();
        bed.dataModel.dispose();
    }
}

describe('the parts of a row with a note on a later page', () => {
    afterEach(() => vi.restoreAllMocks());

    // The parts of a row are measured again with the notes of their pages. A part on a page without notes, before the
    // page of a note, kept as its room the whole body, with the borders the part adds: laid out again in it, it held a
    // line more than its part has room for, past its bottom border, and the page break moved (the Mosaico of Golden
    // Group, page 112: the last line of a cell 0.385 pt past its part, with borders of half a point, in a room 0.5 pt
    // too high). A note on the third page does not change the parts of the first two. Borders of 2/3 px are those of
    // half a point.
    it.each([1, 2 / 3])('with borders %s wide, the parts before the page of the note hold the lines they hold without it', (borderWidth) => {
        const without = rowOfLines(false, borderWidth);
        const withNote = rowOfLines(true, borderWidth);
        expect(without.slice(0, 3)).toEqual([9, 9, 9]);
        expect(withNote.slice(0, 2)).toEqual([9, 9]);
        // the note takes room on its page: the part there holds fewer lines
        expect(withNote[2]).toBeLessThan(9);
    });
});
