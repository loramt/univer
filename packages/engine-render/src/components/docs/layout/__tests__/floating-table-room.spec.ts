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

import {
    BooleanNumber,
    DataStreamTreeTokenType,
    DocumentDataModel,
    DocumentFlavor,
    LocaleService,
    ObjectRelativeFromH,
    ObjectRelativeFromV,
    TableAlignmentType,
    TableRowHeightRule,
    TableSizeType,
    TableTextWrapType,
    Univer,
} from '@univerjs/core';
import { describe, expect, it } from 'vitest';
import { DocumentViewModel } from '../../view-model/document-view-model';
import { DocumentSkeleton } from '../doc-skeleton';

/**
 * A table of one row `height` high, floating and anchored to the top of a page 400 high with margins of 20 (it starts in
 * the top margin), then a paragraph. Returns, page by page, the heights of the slices of the table.
 */
function pageAnchoredTable(height: number): number[][] {
    const T = DataStreamTreeTokenType;
    const rowStream = `${T.TABLE_ROW_START}${T.TABLE_CELL_START}Tabella${T.PARAGRAPH}${T.SECTION_BREAK}${T.TABLE_CELL_END}${T.TABLE_ROW_END}`;
    const tableStream = `${T.TABLE_START}${rowStream}${T.TABLE_END}`;
    const dataStream = `${tableStream}${T.PARAGRAPH}Dopo${T.PARAGRAPH}${T.SECTION_BREAK}`;
    const documentModel = new DocumentDataModel({
        id: 'floating-table-room',
        body: {
            dataStream,
            paragraphs: [{ startIndex: 1 + rowStream.indexOf(T.PARAGRAPH), paragraphId: 'cell' }],
            tables: [{ tableId: 'table', startIndex: 0, endIndex: tableStream.length }],
            sectionBreaks: [
                { sectionId: 'cell', startIndex: 1 + rowStream.indexOf(T.SECTION_BREAK) },
                { sectionId: 'body', startIndex: dataStream.length - 1 },
            ],
        },
        tableSource: {
            table: {
                tableId: 'table',
                align: TableAlignmentType.START,
                indent: { v: 0 },
                textWrap: TableTextWrapType.WRAP,
                overlap: BooleanNumber.FALSE,
                position: {
                    positionH: { relativeFrom: ObjectRelativeFromH.PAGE, posOffset: 0 },
                    positionV: { relativeFrom: ObjectRelativeFromV.PAGE, posOffset: 0 },
                },
                dist: { distT: 0, distB: 0, distL: 0, distR: 0 },
                size: { type: TableSizeType.SPECIFIED, width: { v: 320 } },
                cellMargin: { top: { v: 0 }, bottom: { v: 0 }, start: { v: 0 }, end: { v: 0 } },
                tableRows: [{
                    tableCells: [{ size: { type: TableSizeType.SPECIFIED, width: { v: 320 } } }],
                    trHeight: { val: { v: height }, hRule: TableRowHeightRule.AT_LEAST },
                }],
                tableColumns: [{ size: { type: TableSizeType.SPECIFIED, width: { v: 320 } } }],
            },
        },
        documentStyle: {
            documentFlavor: DocumentFlavor.TRADITIONAL,
            pageSize: { width: 320, height: 400 },
            marginTop: 20,
            marginBottom: 20,
            marginLeft: 20,
            marginRight: 20,
        },
    });
    const univer = new Univer();
    const localeService = univer.__getInjector().get(LocaleService);
    const skeleton = DocumentSkeleton.create(new DocumentViewModel(documentModel), localeService);
    try {
        skeleton.calculate();
        return (skeleton.getSkeletonData()?.pages ?? []).map((page) => [...page.skeTables.values()].map((table) => Math.round(table.height * 100) / 100));
    } finally {
        skeleton.dispose();
        univer.dispose();
    }
}

describe('a floating table anchored to the top of the page', () => {
    // The table fits the page as a line fits its room, exactly: 400 high, from the top of the page, it ends at the
    // bottom of the page and stays whole; 401 high it passes it, as 403 does, and is laid out in the page's height.
    // Univer let it pass by the 2 px of the lines of the layout, and kept a table of 401 whole past the paper.
    it.each([[400, 400], [401, 400], [403, 400]])('%s high, has a first slice %s high', (height, first) => {
        expect(pageAnchoredTable(height)[0]).toEqual([first]);
    });
});
