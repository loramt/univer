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
    HorizontalAlign,
    ObjectRelativeFromH,
    ObjectRelativeFromV,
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
/** The start of a paragraph of the numbered list (a mark the fixture turns into the paragraph's bullet). */
const LIST = '§';
const margin = { start: { v: 4 }, end: { v: 4 }, top: { v: 2 }, bottom: { v: 2 } };

function table(rows: number, autoFit = false): ITable {
    return {
        // an autofit table of Word: its columns divided by their content
        ...(autoFit ? { wordAutoFit: { width: { type: 'auto', value: 0 }, columns: [{ type: 'auto', value: 0 }, { type: 'auto', value: 0 }] } } : {}),
        tableId: 'table',
        align: TableAlignmentType.START,
        indent: { v: 0 },
        textWrap: TableTextWrapType.NONE,
        position: { positionH: { relativeFrom: ObjectRelativeFromH.PAGE }, positionV: { relativeFrom: ObjectRelativeFromV.PAGE } },
        dist: { distT: 0, distB: 0, distL: 0, distR: 0 },
        size: { type: TableSizeType.SPECIFIED, width: { v: 400 } },
        layout: TableLayoutType.FIXED,
        cellMargin: margin,
        tableColumns: [
            { size: { type: TableSizeType.SPECIFIED, width: { v: 120 } } },
            { size: { type: TableSizeType.SPECIFIED, width: { v: 280 } } },
        ],
        tableRows: Array.from({ length: rows }, () => ({
            cantSplit: BooleanNumber.FALSE,
            trHeight: { hRule: TableRowHeightRule.AUTO, val: { v: 0 } },
            tableCells: [{ margin }, { margin }],
        })),
    } as unknown as ITable;
}

/** Words of a pseudo-random text, the same for a seed. */
function words(seed: number, count: number): string {
    let state = seed;
    const next = () => {
        state = (state * 1103515245 + 12345) % 2147483648;
        return state / 2147483648;
    };
    return Array.from({ length: count }, () => 'abcdefghilmnoprstuvz'.slice(0, 2 + Math.floor(next() * 9))).join(' ');
}

/**
 * A body with a paragraph, a table of rows of two cells (a short title, then justified paragraphs; one cell long
 * enough to cross two pages) and a paragraph after it.
 */
function documentWith(edit?: { at: number; insert?: string }, title = 'Corta', autoFit = false) {
    const cell = (paragraphs: string[]) => `${T.TABLE_CELL_START}${paragraphs.map((text) => `${text}${P}`).join('')}${T.SECTION_BREAK}${T.TABLE_CELL_END}`;
    const rows = [
        [['Titolo'], [words(1, 30), words(2, 12)]],
        // an autofit table measures no cell with a list (table-auto-fit.ts): plain paragraphs there
        [['Elenco'], Array.from({ length: 12 }, (_, i) => `${autoFit ? '' : LIST}${words(10 + i, 18 + i)}`)],
        [[title], ['breve testo']],
        [['Lunga'], Array.from({ length: 30 }, (_, i) => words(40 + i, 30))],
    ];
    const tableStream = `${T.TABLE_START}${rows.map(([title, text]) => `${T.TABLE_ROW_START}${cell(title)}${cell(text)}${T.TABLE_ROW_END}`).join('')}${T.TABLE_END}`;
    // the paragraphs of the list: their ends, once the marks leave the text
    const listed = new Set<number>();
    let content = '';
    let open = false;
    for (const char of `Prima${P}${tableStream}Dopo${P}`) {
        if (char === LIST) {
            open = true;
            continue;
        }
        if (char === P && open) {
            listed.add(content.length);
            open = false;
        }
        content += char;
    }
    let tableStart = 'Prima\r'.length;
    let tableEnd = tableStart + tableStream.replaceAll(LIST, '').length;
    if (edit != null) {
        content = edit.insert != null
            ? content.slice(0, edit.at) + edit.insert + content.slice(edit.at)
            : content.slice(0, edit.at) + content.slice(edit.at + 1);
        const delta = edit.insert != null ? edit.insert.length : -1;
        if (edit.at < tableStart) {
            tableStart += delta;
        }
        if (edit.at < tableEnd) {
            tableEnd += delta;
        }
        const moved = [...listed].map((end) => (end >= edit.at ? end + delta : end));
        listed.clear();
        moved.forEach((end) => listed.add(end));
    }
    const dataStream = `${content}${T.SECTION_BREAK}`;
    const bed = createParagraphLayoutTestBed(content.slice(0, -1), {
        body: {
            dataStream,
            textRuns: [{ st: 0, ed: dataStream.length, ts: {} }],
            paragraphs: Array.from(dataStream).flatMap((token, startIndex) => token === P
                ? [{
                    startIndex,
                    paragraphId: `p-${startIndex}`,
                    paragraphStyle: { horizontalAlign: HorizontalAlign.JUSTIFIED },
                    ...(listed.has(startIndex) ? { bullet: { listType: 'ORDER_LIST', listId: 'elenco', nestingLevel: 0 } } : {}),
                }]
                : []),
            sectionBreaks: Array.from(dataStream)
                .flatMap((token, startIndex) => token === T.SECTION_BREAK ? [startIndex] : [])
                .map((startIndex, k) => ({ startIndex, sectionId: `s-${k}` })),
            tables: [{ tableId: 'table', startIndex: tableStart, endIndex: tableEnd }],
        },
        tableSource: { table: table(rows.length, autoFit) },
        documentStyle: {
            documentFlavor: DocumentFlavor.TRADITIONAL,
            textStyle: { ff: 'Arial', fs: 11 },
            pageSize: { width: 440, height: 444 },
            marginLeft: 20,
            marginRight: 20,
            marginTop: 20,
            marginBottom: 20,
        },
    });
    return { bed, dataStream };
}

/**
 * Glyphs of different widths (the canvas measures the outline font at 1024 px: these are about 6 to 13 px at 11 pt),
 * so that lines wrap and a character can move a word to the next line.
 */
function measureGlyphs(): void {
    Reflect.set(FontCache, '_context', null);
    FontCache.invalidateMetrics(() => true);
    vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
        font: '',
        measureText(value: string) {
            const width = [...value].reduce((sum, char) => sum + (char === 'W' ? 900 : char === ' ' ? 300 : 420 + (char.charCodeAt(0) % 3) * 60), 0);
            return { width, fontBoundingBoxAscent: 800, fontBoundingBoxDescent: 200, actualBoundingBoxAscent: 800, actualBoundingBoxDescent: 200 };
        },
    } as unknown as CanvasRenderingContext2D);
}

const OFFSETS = new Set(['st', 'ed', 'paragraphIndex', 'startIndexItem', 'referenceIndex']);

/**
 * A page as a comparable value: everything but the links to the parents, numbers to a millionth; without the offsets
 * for a page the echo does not show (it keeps the offsets of the document before the edit until the layout comes).
 */
function comparable(page: IDocumentSkeletonPage, offsets = true): string {
    // the numbers as they are: the page drawn is the page the layout makes, to the last place (a top of 94.348 against
    // 94.34799999999998 is another page for the comparison of the corpus)
    return JSON.stringify(page, (key, value) => {
        if (key === 'parent' || (!offsets && OFFSETS.has(key))) {
            return undefined;
        }
        if (value instanceof Map) {
            return [...value.entries()];
        }
        return value;
    });
}

/** The first place where two comparable pages differ, for the message of a failure. */
function difference(a: unknown, b: unknown, path = ''): string | null {
    if (JSON.stringify(a) === JSON.stringify(b)) {
        return null;
    }
    if (a == null || b == null || typeof a !== 'object' || typeof b !== 'object') {
        return `${path}: ${JSON.stringify(a)?.slice(0, 80)} → ${JSON.stringify(b)?.slice(0, 80)}`;
    }
    const keys = new Set([...Object.keys(a), ...Object.keys(b)]);
    for (const key of keys) {
        const found = difference((a as Record<string, unknown>)[key], (b as Record<string, unknown>)[key], `${path}.${key}`);
        if (found != null) {
            return found;
        }
    }
    return path;
}

describe('the echo of a character typed or deleted in a table cell', () => {
    afterEach(() => vi.restoreAllMocks());

    it.each([
        ['a fixed table', false],
        ['an autofit table of Word', true],
    ])('shows, whenever it is accepted, the pages that calculate() lays out after the edit, in %s', (_kind, autoFit) => {
        measureGlyphs();
        const { dataStream } = documentWith(undefined, 'Corta', autoFit);
        const letters = [...dataStream].flatMap((char, index) => /[a-z]/.test(char) ? [index] : []);
        let accepted = 0;
        let refused = 0;
        const reasons = new Map<string, number>();
        for (let sample = 0; sample < 80; sample++) {
            const at = letters[(sample * 7919) % letters.length];
            const insert = sample % 3 === 0 ? undefined : sample % 3 === 1 ? 'x' : 'W';
            const before = documentWith(undefined, 'Corta', autoFit);
            const after = documentWith({ at, insert }, 'Corta', autoFit);
            const skeleton = DocumentSkeleton.create(before.bed.viewModel, before.bed.ctx.docsConfig.localeService);
            const expected = DocumentSkeleton.create(after.bed.viewModel, after.bed.ctx.docsConfig.localeService);
            try {
                skeleton.calculate();
                expected.calculate();
                before.bed.viewModel.reset(after.bed.dataModel);
                const result = skeleton.echoTextEdit(insert != null
                    ? { oldStart: at, oldEnd: at, newEnd: at + 1 }
                    : { oldStart: at, oldEnd: at + 1, newEnd: at });
                if (!result.applied) {
                    refused++;
                    reasons.set(result.reason, (reasons.get(result.reason) ?? 0) + 1);
                    continue;
                }
                accepted++;
                const shown = skeleton.getSkeletonData()!.pages;
                const kept = (Reflect.get(skeleton, '_skeletonData') as { pages: IDocumentSkeletonPage[] }).pages;
                const laid = expected.getSkeletonData()!.pages;
                expect(shown.length).toBe(laid.length);
                let echoed = 0;
                for (let index = 0; index < shown.length; index++) {
                    const echo = shown[index] !== kept[index];
                    echoed += echo ? 1 : 0;
                    const mine = comparable(shown[index], echo);
                    const theirs = comparable(laid[index], echo);
                    const found = mine === theirs ? null : difference(JSON.parse(mine), JSON.parse(theirs));
                    expect(found == null ? null : `page ${index + 1}, ${insert ?? 'delete'} at ${at}: ${found}`).toBeNull();
                }
                expect(echoed).toBeGreaterThan(0);
            } finally {
                skeleton.dispose();
                expected.dispose();
            }
        }
        // the sample must exercise the echo, and its refusals
        expect(accepted).toBeGreaterThan(20);
        expect(refused).toBeGreaterThan(0);
        expect([...reasons.keys()].every((reason) => reason !== 'the cell could not be laid out')).toBe(true);
        // eighty layouts of the document twice: slow on a busy machine
    }, 180_000);

    it('leaves the key to the layout when it moves the columns of an autofit table', () => {
        measureGlyphs();
        // a wide letter in the title of the first column: the widest text of that column grows, and with it the column
        const { dataStream } = documentWith(undefined, 'Corta', true);
        const at = dataStream.indexOf('Titolo') + 3;
        const before = documentWith(undefined, 'Corta', true);
        const after = documentWith({ at, insert: 'W' }, 'Corta', true);
        const skeleton = DocumentSkeleton.create(before.bed.viewModel, before.bed.ctx.docsConfig.localeService);
        const expected = DocumentSkeleton.create(after.bed.viewModel, after.bed.ctx.docsConfig.localeService);
        try {
            skeleton.calculate();
            expected.calculate();
            const columnsOf = (target: DocumentSkeleton) => {
                const first = [...target.getSkeletonData()!.pages[0].skeTables.values()][0];
                return first.tableSource.tableColumns.map((column) => column.size.width.v);
            };
            expect(columnsOf(expected)).not.toEqual(columnsOf(skeleton));
            const pages = skeleton.getSkeletonData();
            before.bed.viewModel.reset(after.bed.dataModel);
            const result = skeleton.echoTextEdit({ oldStart: at, oldEnd: at, newEnd: at + 1 });
            expect(result).toEqual({ applied: false, reason: 'columns of an autofit table' });
            expect(skeleton.getSkeletonData()).toBe(pages);
        } finally {
            skeleton.dispose();
            expected.dispose();
        }
    });

    it('leaves the key to the layout when the edited paragraph takes another room', () => {
        measureGlyphs();
        // a title of the narrow cell that grows one letter at a time: the letter that opens a new line is refused
        const cellLines = (pages: IDocumentSkeletonPage[], at: number) => pages.flatMap((page) => [...page.skeTables.values()]
            .flatMap((slice) => slice.rows.flatMap((row) => row.cells.filter((cell) => cell.st <= at && at <= cell.ed)
                .flatMap((cell) => cell.sections.flatMap((section) => section.columns.flatMap((column) => column.lines)))))).length;
        let tried = 0;
        for (let length = 20; length < 120 && tried === 0; length++) {
            const title = 'aaaa '.repeat(80).slice(0, length).trimEnd();
            const { dataStream } = documentWith(undefined, title);
            const at = dataStream.indexOf(title) + title.length;
            const before = documentWith(undefined, title);
            const after = documentWith({ at, insert: 'a' }, title);
            const skeleton = DocumentSkeleton.create(before.bed.viewModel, before.bed.ctx.docsConfig.localeService);
            const expected = DocumentSkeleton.create(after.bed.viewModel, after.bed.ctx.docsConfig.localeService);
            try {
                skeleton.calculate();
                expected.calculate();
                if (cellLines(skeleton.getSkeletonData()!.pages, at) === cellLines(expected.getSkeletonData()!.pages, at)) {
                    continue;
                }
                tried++;
                const pages = skeleton.getSkeletonData();
                before.bed.viewModel.reset(after.bed.dataModel);
                const result = skeleton.echoTextEdit({ oldStart: at, oldEnd: at, newEnd: at + 1 });
                expect(result.applied).toBe(false);
                expect(result.reason).toMatch(/^lines \d+ → \d+$/);
                expect(skeleton.getSkeletonData()).toBe(pages);
                expect(skeleton.hasTextEcho()).toBe(false);
            } finally {
                skeleton.dispose();
                expected.dispose();
            }
        }
        expect(tried).toBe(1);
    });
});
