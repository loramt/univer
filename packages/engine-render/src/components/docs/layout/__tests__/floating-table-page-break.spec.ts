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
import { createParagraphLayoutTestBed } from '../block/paragraph/__tests__/create-paragraph-layout-test-bed';
import { DocumentSkeleton } from '../doc-skeleton';
import { FontCache } from '../shaping-engine/font-cache';

const T = DataStreamTreeTokenType;
const P = T.PARAGRAPH;
const EXACT = { lineSpacing: 20, spacingRule: SpacingRule.EXACT, snapToGrid: BooleanNumber.FALSE };

/** A floating table of one cell of 80 by 30 px, placed 150 px from the margin at the top of its paragraph. */
function floatingTable(tableId: string): ITable {
    const none = { v: 0 };
    return {
        tableId,
        align: TableAlignmentType.START,
        indent: { v: 0 },
        textWrap: TableTextWrapType.WRAP,
        overlap: BooleanNumber.FALSE,
        position: {
            positionH: { relativeFrom: ObjectRelativeFromH.MARGIN, posOffset: 150 },
            positionV: { relativeFrom: ObjectRelativeFromV.PARAGRAPH, posOffset: 0 },
        },
        dist: { distT: 0, distB: 0, distL: 0, distR: 0 },
        size: { type: TableSizeType.SPECIFIED, width: { v: 80 } },
        layout: TableLayoutType.FIXED,
        cellMargin: { start: none, end: none, top: none, bottom: none },
        tableColumns: [{ size: { type: TableSizeType.SPECIFIED, width: { v: 80 } } }],
        tableRows: [{ trHeight: { hRule: TableRowHeightRule.EXACT, val: { v: 30 } }, tableCells: [{}] }],
    } as unknown as ITable;
}

describe('a floating table anchored after a paragraph with a page break before it', () => {
    afterEach(() => vi.restoreAllMocks());

    it('lays the body out whole', () => {
        // The probe varchi-tabelle-15 of the bench: each case is a label, a floating table at the top of the paragraph
        // after it, which touches the label's line, and that paragraph; the labels after the first have a page break
        // before them. The table touching the line laid the body out again from the label, and the floating table kept
        // on the page for that counted as content: the label opened a new page each time, until the layout gave up
        // with the text of the second case and of the third lost.
        Reflect.set(FontCache, '_context', null);
        FontCache.invalidateMetrics(() => true);
        vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
            font: '',
            measureText(this: CanvasRenderingContext2D, value: string) {
                const match = /([\d.]+)(px|pt)/.exec(this.font);
                const scale = (match ? Number(match[1]) * (match[2] === 'pt' ? 4 / 3 : 1) : 11 * 4 / 3) / (11 * 4 / 3);
                return { width: value.length * 4 * scale, fontBoundingBoxAscent: 8 * scale, fontBoundingBoxDescent: 2 * scale, actualBoundingBoxAscent: 8 * scale, actualBoundingBoxDescent: 2 * scale };
            },
        } as unknown as CanvasRenderingContext2D);
        const table = (id: string) => `${T.TABLE_START}${T.TABLE_ROW_START}${T.TABLE_CELL_START}${id}${P}${T.SECTION_BREAK}${T.TABLE_CELL_END}${T.TABLE_ROW_END}${T.TABLE_END}`;
        const filler = (k: number) => Array.from({ length: 30 }, () => `f${k}`).join(' ');
        const cases = [1, 2, 3].map((k) => ({ label: `L${k}`, table: table(`T${k}`), filler: filler(k) }));
        let content = '';
        const tables: Array<{ tableId: string; startIndex: number; endIndex: number }> = [];
        const breaks = new Set<number>();
        for (const [index, item] of cases.entries()) {
            content += `${item.label}${P}`;
            if (index > 0) {
                breaks.add(content.length - 1);
            }
            tables.push({ tableId: `table-${index + 1}`, startIndex: content.length, endIndex: content.length + item.table.length });
            content += `${item.table}${item.filler}${P}`;
        }
        const dataStream = `${content}${T.SECTION_BREAK}`;
        const bed = createParagraphLayoutTestBed(content.slice(0, -1), {
            body: {
                dataStream,
                paragraphs: Array.from(dataStream).flatMap((token, startIndex) => token === P
                    ? [{ startIndex, paragraphId: `p-${startIndex}`, paragraphStyle: { ...EXACT, ...(breaks.has(startIndex) ? { pageBreakBefore: BooleanNumber.TRUE } : {}) } }]
                    : []),
                sectionBreaks: Array.from(dataStream).flatMap((token, startIndex) => token === T.SECTION_BREAK ? [{ startIndex, sectionId: `s-${startIndex}` }] : []),
                tables,
            },
            tableSource: Object.fromEntries(tables.map(({ tableId }) => [tableId, floatingTable(tableId)])),
            documentStyle: {
                documentFlavor: DocumentFlavor.TRADITIONAL,
                textStyle: { ff: 'Arial', fs: 11 },
                pageSize: { width: 300, height: 300 },
                marginLeft: 20,
                marginRight: 20,
                marginTop: 20,
                marginBottom: 20,
            },
        });
        const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
        try {
            skeleton.calculate();
            const pages = skeleton.getSkeletonData()!.pages;
            const text = pages.map((page) => page.sections.flatMap((section) => section.columns.flatMap((column) => column.lines
                .flatMap((line) => line.divides.flatMap((divide) => divide.glyphGroup.map((glyph) => glyph.content)))))
                .join('')
                .replace(/\r/g, ' '));
            // one case a page, its label first and all the words of its paragraph
            expect(pages).toHaveLength(3);
            for (const [index, item] of cases.entries()) {
                expect(text[index].startsWith(item.label)).toBe(true);
                expect(text[index].split(/\s+/).filter((word) => word === `f${index + 1}`)).toHaveLength(30);
                expect(pages[index].skeTables.size).toBe(1);
            }
        } finally {
            skeleton.dispose();
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    });
});
