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
import type { IDocumentSkeletonTable } from '../../../../basics/i-document-skeleton-cached';
import { createParagraphLayoutTestBed } from '../block/paragraph/__tests__/create-paragraph-layout-test-bed';
import { DocumentSkeleton } from '../doc-skeleton';
import { FontCache } from '../shaping-engine/font-cache';

const T = DataStreamTreeTokenType;
const P = T.PARAGRAPH;
const cell = (content: string) => `${T.TABLE_CELL_START}${content}${T.SECTION_BREAK}${T.TABLE_CELL_END}`;
const oneCellTable = (content: string) => `${T.TABLE_START}${T.TABLE_ROW_START}${cell(content)}${T.TABLE_ROW_END}${T.TABLE_END}`;
const border = (width: number) => ({ color: { rgb: '#000000' }, width: { v: width }, dashStyle: 1 });

function tableSource(tableId: string, top: number, bottom: number, wordLayout?: string): ITable {
    const margin = { start: { v: 4 }, end: { v: 4 }, top: { v: 0 }, bottom: { v: 0 } };
    return {
        tableId,
        align: TableAlignmentType.START,
        indent: { v: 0 },
        textWrap: TableTextWrapType.NONE,
        position: { positionH: { relativeFrom: ObjectRelativeFromH.PAGE }, positionV: { relativeFrom: ObjectRelativeFromV.PAGE } },
        dist: { distT: 0, distB: 0, distL: 0, distR: 0 },
        size: { type: TableSizeType.SPECIFIED, width: { v: 300 } },
        layout: TableLayoutType.FIXED,
        ...(wordLayout ? { wordLayout } : {}),
        cellMargin: margin,
        tableColumns: [{ size: { type: TableSizeType.SPECIFIED, width: { v: 300 } } }],
        tableRows: [{
            cantSplit: BooleanNumber.FALSE,
            trHeight: { hRule: TableRowHeightRule.AUTO, val: { v: 0 } },
            tableCells: [{ margin, borderTop: border(top), borderBottom: border(bottom), borderLeft: border(1), borderRight: border(1) }],
        }],
    } as unknown as ITable;
}

/** Lays out a document of the given stream, paragraphs everywhere but at `structural`, and returns its tables. */
function layout(content: string, tables: Array<{ id: string; start: number; end: number; top: number; bottom: number; wordLayout?: string }>, flavor: DocumentFlavor, structural: number[], markSpacing: Record<number, number> = {}) {
    Reflect.set(FontCache, '_context', null);
    FontCache.invalidateMetrics(() => true);
    vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
        font: '',
        measureText(this: CanvasRenderingContext2D, value: string) {
            return { width: value.length * 4, fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2, actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2 };
        },
    } as unknown as CanvasRenderingContext2D);
    const dataStream = `${content}${T.SECTION_BREAK}`;
    const bed = createParagraphLayoutTestBed(content.slice(0, -1), {
        body: {
            dataStream,
            paragraphs: Array.from(dataStream).flatMap((token, startIndex) => token === P && !structural.includes(startIndex)
                ? [{ startIndex, paragraphId: `p-${startIndex}`, paragraphStyle: { lineSpacing: markSpacing[startIndex] ?? 16, spacingRule: SpacingRule.EXACT, snapToGrid: BooleanNumber.FALSE } }]
                : []),
            sectionBreaks: Array.from(dataStream).flatMap((token, startIndex) => token === T.SECTION_BREAK ? [{ startIndex, sectionId: `s-${startIndex}` }] : []),
            tables: tables.map(({ id, start, end }) => ({ tableId: id, startIndex: start, endIndex: end })),
        },
        tableSource: Object.fromEntries(tables.map(({ id, top, bottom, wordLayout }) => [id, tableSource(id, top, bottom, wordLayout)])),
        documentStyle: { documentFlavor: flavor, textStyle: { ff: 'Arial', fs: 11 }, pageSize: { width: 600, height: 800 }, marginLeft: 20, marginRight: 20, marginTop: 20, marginBottom: 20 },
    });
    const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
    try {
        skeleton.calculate();
        const found = new Map<string, IDocumentSkeletonTable>();
        const visit = (tablesOfPage: Map<string, IDocumentSkeletonTable> | undefined) => {
            for (const table of tablesOfPage?.values() ?? []) {
                found.set(table.tableId, table);
                table.rows.forEach((row) => row.cells.forEach((page) => visit(page.skeTables)));
            }
        };
        skeleton.getSkeletonData()!.pages.forEach((page) => visit(page.skeTables));
        return found;
    } finally {
        bed.viewModel.dispose();
        bed.dataModel.dispose();
    }
}

describe('tables that follow each other in a Word document', () => {
    afterEach(() => vi.restoreAllMocks());

    // "Prima", table a, the structural mark of the converter (no paragraph), table b and "Dopo" in the paragraph of b.
    function twoTables(flavor: DocumentFlavor, bottomOfA: number, topOfB: number, structural = true, layouts: [string?, string?] = []) {
        const a = oneCellTable(`A${P}`);
        const b = oneCellTable(`B${P}`);
        const before = `Prima${P}`;
        const content = `${before}${a}${P}${b}Dopo${P}`;
        const startOfB = before.length + a.length + 1;
        const tables = layout(content, [
            { id: 'a', start: before.length, end: before.length + a.length, top: 2, bottom: bottomOfA, wordLayout: layouts[0] },
            { id: 'b', start: startOfB, end: startOfB + b.length, top: topOfB, bottom: 2, wordLayout: layouts[1] },
        ], flavor, structural ? [before.length + a.length] : []);
        const tableA = [...tables.values()].find((table) => table.tableId.startsWith('a'))!;
        const tableB = [...tables.values()].find((table) => table.tableId.startsWith('b'))!;
        return tableB.top - (tableA.top + tableA.height);
    }

    // The verifier's probes v9-ad-*, C1b of the ninth check: Word's rows follow each other every 12 pt, as in one table.
    it('share the border between them, as rows of one table', () => {
        expect(twoTables(DocumentFlavor.TRADITIONAL, 2, 2)).toBeCloseTo(-2, 6);
    });

    it('share the narrower of two borders, so that the wider one stays between them', () => {
        expect(twoTables(DocumentFlavor.TRADITIONAL, 4, 2)).toBeCloseTo(-2, 6);
        expect(twoTables(DocumentFlavor.TRADITIONAL, 2, 6)).toBeCloseTo(-2, 6);
    });

    // Word joins only tables of one layout (probe autofit-di-fila, D1 and D2): a fixed table and an autofit one keep
    // both their borders between them, as two tables do.
    it('keep both borders when one is fixed and the other autofit', () => {
        expect(twoTables(DocumentFlavor.TRADITIONAL, 2, 2, true, ['autofit', 'fixed'])).toBeCloseTo(0, 6);
        expect(twoTables(DocumentFlavor.TRADITIONAL, 2, 2, true, ['fixed', 'autofit'])).toBeCloseTo(0, 6);
        expect(twoTables(DocumentFlavor.TRADITIONAL, 2, 2, true, ['fixed', 'fixed'])).toBeCloseTo(-2, 6);
        expect(twoTables(DocumentFlavor.TRADITIONAL, 2, 2, true, ['autofit', 'autofit'])).toBeCloseTo(-2, 6);
    });

    // There the mark between them is a line of its own, and no table moves into the other.
    it('keep both borders in a document that is not Word', () => {
        expect(twoTables(DocumentFlavor.MODERN, 2, 2)).toBeGreaterThanOrEqual(0);
    });

    it('keep both borders with a paragraph between them', () => {
        expect(twoTables(DocumentFlavor.TRADITIONAL, 2, 2, false)).toBeGreaterThan(0);
    });
});

describe('the paragraph that closes a cell right after a table in it', () => {
    afterEach(() => vi.restoreAllMocks());

    // "Prima", then a table whose only cell holds a table and the paragraph every cell ends with, `spacing` high.
    function outerRowHeight(flavor: DocumentFlavor, spacing: number) {
        const inner = oneCellTable(`x${P}`);
        const before = `Prima${P}`;
        const outerStart = before.length;
        const innerStart = outerStart + 3;
        const mark = innerStart + inner.length;
        const outer = `${T.TABLE_START}${T.TABLE_ROW_START}${T.TABLE_CELL_START}${inner}${P}${T.SECTION_BREAK}${T.TABLE_CELL_END}${T.TABLE_ROW_END}${T.TABLE_END}`;
        const content = `${before}${outer}Dopo${P}`;
        const tables = layout(content, [
            { id: 'o', start: outerStart, end: outerStart + outer.length, top: 2, bottom: 2 },
            { id: 'i', start: innerStart, end: innerStart + inner.length, top: 2, bottom: 2 },
        ], flavor, [], { [mark]: spacing });
        return [...tables.values()].find((table) => table.tableId.startsWith('o'))!.rows[0].height;
    }

    // Word ends the row with the inner table (the verifier's probes v9-ad-tre and v9-ad-fine): the paragraph takes no room.
    it('takes no room in a Word document', () => {
        expect(outerRowHeight(DocumentFlavor.TRADITIONAL, 10)).toBeCloseTo(outerRowHeight(DocumentFlavor.TRADITIONAL, 20), 6);
    });

    it('keeps its line in a document that is not Word', () => {
        expect(outerRowHeight(DocumentFlavor.MODERN, 20) - outerRowHeight(DocumentFlavor.MODERN, 10)).toBeCloseTo(10, 6);
    });
});
