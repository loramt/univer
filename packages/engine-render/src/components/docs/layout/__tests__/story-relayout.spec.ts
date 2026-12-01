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

import type { IDocumentBody, IDocumentData } from '@univerjs/core';
import {
    BooleanNumber,
    CustomRangeType,
    DataStreamTreeTokenType,
    DocumentDataModel,
    DocumentFlavor,
    LocaleService,
    LocaleType,
    ObjectRelativeFromH,
    ObjectRelativeFromV,
    PositionedObjectLayoutType,
    TableAlignmentType,
    TableRowHeightRule,
    TableSizeType,
    TableTextWrapType,
    Univer,
    WrapTextType,
} from '@univerjs/core';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { DocumentViewModel } from '../../view-model/document-view-model';
import { DocumentSkeleton } from '../doc-skeleton';
import { FontCache } from '../shaping-engine/font-cache';
import { StoryRelayout } from '../story-relayout';

// The stories-only layout of the field retry can be switched off, to compare it with the full second pass.
const control = vi.hoisted(() => ({ enabled: true, results: [] as number[] }));
vi.mock('../story-relayout', async (importOriginal) => {
    const actual = await importOriginal<typeof import('../story-relayout')>();
    return {
        ...actual,
        layoutStoriesForFieldRetry: (...args: Parameters<typeof actual.layoutStoriesForFieldRetry>) => {
            const result = control.enabled ? actual.layoutStoriesForFieldRetry(...args) : actual.StoryRelayout.NOT_TRIED;
            control.results.push(result);
            return result;
        },
    };
});

const T = DataStreamTreeTokenType;

function mockCanvasTextMetrics(baseFontSize = 11, advance = 8) {
    Reflect.set(FontCache, '_context', null);
    FontCache.invalidateMetrics(() => true);
    return vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
        font: '',
        measureText(this: CanvasRenderingContext2D, text: string) {
            const size = this.font.match(/([\d.]+)(px|pt)/);
            const points = size ? Number(size[1]) * (size[2] === 'px' ? 0.75 : 1) : baseFontSize;
            return {
                width: text.length * advance * points / baseFontSize,
                fontBoundingBoxAscent: 8 * points / baseFontSize,
                fontBoundingBoxDescent: 2 * points / baseFontSize,
                actualBoundingBoxAscent: 8 * points / baseFontSize,
                actualBoundingBoxDescent: 2 * points / baseFontSize,
            };
        },
    } as unknown as CanvasRenderingContext2D);
}

function normalizeSkeleton(value: unknown): unknown {
    if (typeof value === 'number' && Object.is(value, -0)) {
        return 0;
    }
    if (value instanceof Map) {
        return [...value.entries()]
            .sort(([left], [right]) => String(left).localeCompare(String(right)))
            .map(([key, entryValue]) => [key, normalizeSkeleton(entryValue)]);
    }
    if (Array.isArray(value)) {
        return value.map(normalizeSkeleton);
    }
    if (value != null && typeof value === 'object') {
        return Object.fromEntries(
            Object.entries(value)
                .filter(([key]) => key !== 'parent')
                .map(([key, entryValue]) => [key, normalizeSkeleton(entryValue)])
        );
    }
    return value;
}

/** A body of one paragraph per page: `count` letters, each after a page break. */
function pagesBody(count: number, text = (index: number) => String.fromCharCode(65 + index)): IDocumentBody {
    let dataStream = '';
    const paragraphs = [];
    for (let index = 0; index < count; index++) {
        dataStream += text(index);
        paragraphs.push({
            paragraphId: `p${index}`,
            startIndex: dataStream.length,
            ...(index > 0 ? { paragraphStyle: { pageBreakBefore: BooleanNumber.TRUE } } : {}),
        });
        dataStream += T.PARAGRAPH;
    }
    dataStream += T.SECTION_BREAK;
    return { dataStream, paragraphs, sectionBreaks: [{ sectionId: 'body-section', startIndex: dataStream.length - 1 }] };
}

/**
 * A story with a field: `before` + the field (its cached result `cached`) + `after`, then the other paragraphs.
 * In a table cell of `cellWidth` when given.
 */
function fieldStory(
    fieldType: 'PAGE' | 'NUMPAGES',
    { before = 'x ', cached = '9', after = ' z', paragraphs: more = [] as string[], cellWidth = 0, tableId = '' } = {}
): IDocumentBody {
    const fieldText = `${before}${T.CUSTOM_RANGE_START}${cached}${T.CUSTOM_RANGE_END}${after}${T.PARAGRAPH}${more.map((text) => `${text}${T.PARAGRAPH}`).join('')}`;
    const cellOffset = cellWidth > 0 ? 3 : 0;
    const content = cellWidth > 0
        ? `${T.TABLE_START}${T.TABLE_ROW_START}${T.TABLE_CELL_START}${fieldText}${T.SECTION_BREAK}${T.TABLE_CELL_END}${T.TABLE_ROW_END}${T.TABLE_END}${T.PARAGRAPH}`
        : fieldText;
    const dataStream = `${content}${T.SECTION_BREAK}`;
    const start = cellOffset + before.length;
    return {
        dataStream,
        paragraphs: [...dataStream.matchAll(/\r/g)].map((match, index) => ({ paragraphId: `${fieldType}-${index}`, startIndex: match.index! })),
        sectionBreaks: [...dataStream.matchAll(/\n/g)].map((match, index) => ({ sectionId: `${fieldType}-section-${index}`, startIndex: match.index! })),
        tables: cellWidth > 0 ? [{ tableId, startIndex: 0, endIndex: dataStream.length - 2 }] : [],
        customRanges: [{
            rangeId: `${fieldType}-field`,
            rangeType: CustomRangeType.FIELD,
            startIndex: start,
            endIndex: start + cached.length + 1,
            wholeEntity: false,
            properties: { fieldType },
        }],
    };
}

function narrowTable(tableId: string, width: number) {
    return {
        tableId,
        align: TableAlignmentType.START,
        indent: { v: 0 },
        textWrap: TableTextWrapType.NONE,
        position: { positionH: { relativeFrom: ObjectRelativeFromH.PAGE }, positionV: { relativeFrom: ObjectRelativeFromV.PAGE } },
        dist: { distT: 0, distB: 0, distL: 0, distR: 0 },
        size: { type: TableSizeType.SPECIFIED, width: { v: width } },
        cellMargin: { top: { v: 0 }, bottom: { v: 0 }, start: { v: 0 }, end: { v: 0 } },
        tableRows: [{ tableCells: [{}], trHeight: { val: { v: 0 }, hRule: TableRowHeightRule.AUTO } }],
        tableColumns: [{ size: { type: TableSizeType.SPECIFIED, width: { v: width } } }],
    };
}

function documentStyle(overrides: IDocumentData['documentStyle'] = {}): IDocumentData['documentStyle'] {
    return {
        documentFlavor: DocumentFlavor.TRADITIONAL,
        pageSize: { width: 300, height: 400 },
        marginLeft: 16,
        marginRight: 16,
        marginTop: 60,
        marginBottom: 60,
        marginHeader: 5,
        marginFooter: 5,
        textStyle: { ff: 'Arial', fs: 11 },
        // Word fits a shared story with PAGE and without NUMPAGES against its widest page label from mode 11: the second
        // pass changes the stories.
        compatibilitySettings: { compatibilityMode: '15' },
        defaultHeaderId: 'header',
        ...overrides,
    };
}

/** Lays the document out with or without the stories-only retry: its skeleton, and what the retry did. */
function layout(snapshot: IDocumentData, storiesOnly: boolean) {
    control.enabled = storiesOnly;
    control.results = [];
    const univer = new Univer();
    const locale = univer.__getInjector().get(LocaleService);
    locale.setLocale(LocaleType.EN_US);
    const skeleton = DocumentSkeleton.create(
        univer.__getInjector().createInstance(DocumentViewModel, univer.__getInjector().createInstance(DocumentDataModel, structuredClone(snapshot))),
        locale
    );
    try {
        const createSkeleton = vi.spyOn(skeleton as unknown as { _createSkeleton: () => unknown }, '_createSkeleton');
        skeleton.calculate();
        const data = skeleton.getSkeletonData()!;
        return {
            data,
            normalized: normalizeSkeleton(data),
            results: [...control.results],
            passes: createSkeleton.mock.calls.length,
        };
    } finally {
        skeleton.dispose();
        univer.dispose();
    }
}

/** The stories-only retry gives the skeleton of the full second pass; `expected` says whether it kept the body. */
function expectSameAsTwoPasses(snapshot: IDocumentData, expected: StoryRelayout) {
    const storiesOnly = layout(snapshot, true);
    const twoPasses = layout(snapshot, false);
    expect(twoPasses.passes).toBe(2);
    expect(storiesOnly.results).toEqual([expected]);
    expect(storiesOnly.passes).toBe(expected === StoryRelayout.REUSED ? 1 : 2);
    expect(storiesOnly.normalized).toEqual(twoPasses.normalized);
    return storiesOnly.data;
}

/** The text of a story, its tables too: the content of its glyphs in the order of the skeleton. */
function storyContent(value: unknown, seen = new Set<unknown>()): string {
    if (value == null || typeof value !== 'object' || seen.has(value)) {
        return '';
    }
    seen.add(value);
    if (value instanceof Map) {
        return [...value.values()].map((entry) => storyContent(entry, seen)).join('');
    }
    if (Array.isArray(value)) {
        return value.map((entry) => storyContent(entry, seen)).join('');
    }
    const record = value as Record<string, unknown>;
    if (Array.isArray(record.glyphGroup)) {
        return (record.glyphGroup as Array<{ content?: string }>).map((glyph) => glyph.content ?? '').join('');
    }
    return Object.entries(record)
        .filter(([key]) => key !== 'parent')
        .map(([, entry]) => storyContent(entry, seen))
        .join('');
}

function cellStoryText(page: unknown) {
    return storyContent(page).replace(/[\u001A-\u001F\r\n]/g, '');
}

function storyText(page: { sections: Array<{ columns: Array<{ lines: Array<{ divides: Array<{ glyphGroup: Array<{ content: string }> }> }> }> }> }) {
    return page.sections
        .flatMap((section) => section.columns.flatMap((column) => column.lines.flatMap((line) => line.divides.flatMap((divide) => divide.glyphGroup.map((glyph) => glyph.content)))))
        .join('')
        .replace(/[\u001E\u001F\r\n]/g, '');
}

describe('stories laid out again for the page fields', () => {
    let measure: ReturnType<typeof mockCanvasTextMetrics>;
    beforeEach(() => {
        measure = mockCanvasTextMetrics(11, 8);
    });
    afterEach(() => {
        measure.mockRestore();
        control.enabled = true;
    });

    it('lays the body out again when a page field in a narrow cell wraps at three digits', () => {
        // "x 99 z" fills the 48 px cell; the second pass gives every page the widest label, "100", which wraps.
        const snapshot: IDocumentData = {
            id: 'narrow-page-field',
            tableSource: { cell: narrowTable('cell', 48) },
            body: pagesBody(2),
            headers: { header: { headerId: 'header', body: fieldStory('PAGE', { cellWidth: 48, tableId: 'cell' }) } },
            documentStyle: documentStyle({ pageNumberStart: 99, pageSize: { width: 80, height: 400 }, marginTop: 10 }),
        };
        const data = expectSameAsTwoPasses(snapshot, StoryRelayout.CHANGED);
        // Both pages leave the room of the two-line header to the body.
        expect(data.pages).toHaveLength(2);
        expect(data.pages[0].marginTop).toBe(data.pages[1].marginTop);
        expect(data.pages[0].marginTop).toBeGreaterThan(10);
    });

    it('lays the body out again when a page count in a narrow cell wraps at two digits', () => {
        // "x 9 z" fills the 40 px cell with the cached count; the second pass gives the count of the ten pages, "10",
        // which wraps on every page.
        const snapshot: IDocumentData = {
            id: 'narrow-page-count',
            tableSource: { cell: narrowTable('cell', 40) },
            body: pagesBody(10),
            headers: { header: { headerId: 'header', body: fieldStory('NUMPAGES', { cellWidth: 40, tableId: 'cell' }) } },
            documentStyle: documentStyle({ pageSize: { width: 80, height: 400 }, marginTop: 10 }),
        };
        const data = expectSameAsTwoPasses(snapshot, StoryRelayout.CHANGED);
        // Every page leaves the room of the two-line header to the body.
        expect(data.pages).toHaveLength(10);
        expect(new Set(data.pages.map((page) => page.marginTop)).size).toBe(1);
        expect(data.pages[0].marginTop).toBeGreaterThan(10);
    });

    it('gives the header with the page count of each page the room its own page number takes', () => {
        // "x 99 z" fills the 48 px cell on the first page, "x 100 z" wraps on the second, and the page count is in the
        // cell too: Word lays such a header out page by page, with the number of each page (probes campi-testata-15 and
        // -12 of the bench, where the body of the pages whose number wraps starts lower), and the first pass already does.
        const story = fieldStory('PAGE', { cellWidth: 48, tableId: 'cell', paragraphs: [`${T.CUSTOM_RANGE_START}2${T.CUSTOM_RANGE_END}`] });
        const count = story.dataStream.lastIndexOf(T.CUSTOM_RANGE_START);
        story.customRanges!.push({
            rangeId: 'NUMPAGES-field',
            rangeType: CustomRangeType.FIELD,
            startIndex: count,
            endIndex: count + 2,
            wholeEntity: false,
            properties: { fieldType: 'NUMPAGES' },
        });
        const snapshot: IDocumentData = {
            id: 'narrow-page-field-count',
            tableSource: { cell: narrowTable('cell', 48) },
            body: pagesBody(2),
            headers: { header: { headerId: 'header', body: story } },
            documentStyle: documentStyle({ pageNumberStart: 99, pageSize: { width: 80, height: 400 }, marginTop: 10 }),
        };
        const data = expectSameAsTwoPasses(snapshot, StoryRelayout.REUSED);
        expect(data.pages).toHaveLength(2);
        expect(data.pages[1].marginTop).toBeGreaterThan(data.pages[0].marginTop);
    });

    it('keeps the body when the stories take the same room, with the labels of the second pass', () => {
        const snapshot: IDocumentData = {
            id: 'wide-page-field',
            body: pagesBody(3),
            headers: { header: { headerId: 'header', body: fieldStory('PAGE') } },
            documentStyle: documentStyle({ pageNumberStart: 99 }),
        };
        const data = expectSameAsTwoPasses(snapshot, StoryRelayout.REUSED);
        expect(data.pages.map((page) => storyText(data.skeHeaders.get('header')!.get(page.headerLayoutKey!)!))).toEqual(['x 99 z', 'x 100 z', 'x 101 z']);
    });

    it('keeps the body with a different first page', () => {
        const body = pagesBody(3);
        // In a Word document the first page of a section has its own story when the section says so (w:titlePg).
        body.sectionBreaks![0] = { ...body.sectionBreaks![0], useFirstPageHeaderFooter: BooleanNumber.TRUE };
        const snapshot: IDocumentData = {
            id: 'first-page-story',
            body,
            headers: {
                header: { headerId: 'header', body: fieldStory('PAGE') },
                first: { headerId: 'first', body: fieldStory('PAGE', { before: 'first ', paragraphs: ['title'] }) },
            },
            documentStyle: documentStyle({ useFirstPageHeaderFooter: BooleanNumber.TRUE, firstPageHeaderId: 'first' }),
        };
        const data = expectSameAsTwoPasses(snapshot, StoryRelayout.REUSED);
        expect(data.pages.map((page) => page.headerId)).toEqual(['first', 'header', 'header']);
        expect(storyText(data.skeHeaders.get('first')!.get(data.pages[0].headerLayoutKey!)!)).toBe('first 1 ztitle');
    });

    it('keeps the body with different even and odd pages', () => {
        const snapshot: IDocumentData = {
            id: 'even-odd-stories',
            body: pagesBody(4),
            headers: {
                header: { headerId: 'header', body: fieldStory('PAGE') },
                even: { headerId: 'even', body: fieldStory('PAGE', { before: 'even ' }) },
            },
            footers: {
                footer: { footerId: 'footer', body: fieldStory('PAGE', { before: 'odd ' }) },
                evenFooter: { footerId: 'evenFooter', body: fieldStory('NUMPAGES', { before: 'of ', cached: '99' }) },
            },
            documentStyle: documentStyle({
                evenAndOddHeaders: BooleanNumber.TRUE,
                evenPageHeaderId: 'even',
                defaultFooterId: 'footer',
                evenPageFooterId: 'evenFooter',
            }),
        };
        const data = expectSameAsTwoPasses(snapshot, StoryRelayout.REUSED);
        expect(data.pages.map((page) => page.headerId)).toEqual(['header', 'even', 'header', 'even']);
        expect(data.pages.map((page) => page.footerId)).toEqual(['footer', 'evenFooter', 'footer', 'evenFooter']);
        expect(storyText(data.skeFooters.get('evenFooter')!.get(data.pages[1].footerLayoutKey!)!)).toBe('of 4 z');
    });

    it('keeps the body with NUMPAGES, which knows the page count only in the second pass', () => {
        const snapshot: IDocumentData = {
            id: 'page-count-story',
            body: pagesBody(3),
            headers: { header: { headerId: 'header', body: fieldStory('PAGE') } },
            footers: { footer: { footerId: 'footer', body: fieldStory('NUMPAGES', { before: 'of ', cached: '999' }) } },
            documentStyle: documentStyle({ defaultFooterId: 'footer' }),
        };
        const data = expectSameAsTwoPasses(snapshot, StoryRelayout.REUSED);
        for (const page of data.pages) {
            expect(storyText(data.skeFooters.get('footer')!.get(page.footerLayoutKey!)!)).toBe('of 3 z');
        }
    });

    it('lays the body out again when NUMPAGES takes other room once the page count is known', () => {
        // The first pass shows the pages laid out so far: "of 9 z" fills the 48 px cell at the foot of the first nine
        // pages; the count, "10", wraps on all of them.
        const snapshot: IDocumentData = {
            id: 'narrow-page-count',
            tableSource: { cell: narrowTable('cell', 48) },
            body: pagesBody(10),
            headers: {},
            footers: { footer: { footerId: 'footer', body: fieldStory('NUMPAGES', { before: 'of ', cached: '1', cellWidth: 48, tableId: 'cell' }) } },
            documentStyle: documentStyle({ defaultHeaderId: '', defaultFooterId: 'footer', pageSize: { width: 80, height: 400 }, marginBottom: 10 }),
        };
        const data = expectSameAsTwoPasses(snapshot, StoryRelayout.CHANGED);
        for (const page of data.pages) {
            expect(cellStoryText(data.skeFooters.get('footer')!.get(page.footerLayoutKey!)!)).toBe('of 10 z');
        }
    });

    it('lays a Word document out the first time with the pages laid out so far, never with the count the file keeps', () => {
        // Word for Windows (probes cento of the bench, "Pagina PAGE di NUMPAGES" in a cell where three digits wrap):
        // with 1, 99 or 100 kept in the file, the same pages. The cached "9999" would wrap in the 48 px cell; the first
        // pass shows "1" and "2", which do not, as the count does not: the body of the first pass stays.
        const snapshot: IDocumentData = {
            id: 'narrow-page-count-kept',
            tableSource: { cell: narrowTable('cell', 48) },
            body: pagesBody(2),
            headers: {},
            footers: { footer: { footerId: 'footer', body: fieldStory('NUMPAGES', { before: 'of ', cached: '9999', cellWidth: 48, tableId: 'cell' }) } },
            documentStyle: documentStyle({ defaultHeaderId: '', defaultFooterId: 'footer', pageSize: { width: 80, height: 400 }, marginBottom: 10 }),
        };
        const data = expectSameAsTwoPasses(snapshot, StoryRelayout.REUSED);
        for (const page of data.pages) {
            expect(cellStoryText(data.skeFooters.get('footer')!.get(page.footerLayoutKey!)!)).toBe('of 2 z');
        }
    });

    it('takes the pages a Word document has whatever count the file keeps', () => {
        // 140 lines take 9 pages under a footer of one line and 10 under one of two: the count "10" wraps in the
        // 48 px cell, "9" does not. Kept as "10" in the file, a first pass with it gave 10 pages, and 10 again after
        // it; Word gives 9 (cento-6150 of the bench: 98 pages with 99 or 100 kept, the count that wraps).
        const lines = (count: number): IDocumentBody => {
            const dataStream = `${'B\r'.repeat(count)}\n`;
            return {
                dataStream,
                paragraphs: [...dataStream.matchAll(/\r/g)].map((match, index) => ({ paragraphId: `line-${index}`, startIndex: match.index! })),
                sectionBreaks: [{ sectionId: 'body-section', startIndex: dataStream.length - 1 }],
            };
        };
        const document = (cached: string): IDocumentData => ({
            id: 'kept-page-count',
            tableSource: { cell: narrowTable('cell', 48) },
            body: lines(140),
            headers: {},
            footers: { footer: { footerId: 'footer', body: fieldStory('NUMPAGES', { before: 'of ', cached, cellWidth: 48, tableId: 'cell' }) } },
            documentStyle: documentStyle({ defaultHeaderId: '', defaultFooterId: 'footer', pageSize: { width: 80, height: 200 }, marginTop: 10, marginBottom: 10 }),
        });
        const kept = layout(document('10'), true);
        const small = layout(document('1'), true);
        expect(kept.data.pages).toHaveLength(9);
        expect(kept.data.pages.map((page) => [page.st, page.ed, page.marginBottom])).toEqual(
            small.data.pages.map((page) => [page.st, page.ed, page.marginBottom])
        );
        for (const page of kept.data.pages) {
            expect(cellStoryText(kept.data.skeFooters.get('footer')!.get(page.footerLayoutKey!)!)).toBe('of 9 z');
        }
    });

    function drawingStory(anchorAfterField: boolean, fieldType: 'PAGE' | 'NUMPAGES' = 'PAGE'): { body: IDocumentBody; drawing: NonNullable<IDocumentData['drawings']>[string] } {
        // The drawing hangs from the header into the body, which wraps around it.
        const story = fieldStory(fieldType, { paragraphs: [`${T.CUSTOM_BLOCK}`] });
        if (anchorAfterField) {
            // The field fills a 40 px paragraph: "x 9 z" fits, "x 10 z" takes two lines and moves the paragraph after it.
            story.paragraphs![0] = { ...story.paragraphs![0], paragraphStyle: { indentEnd: { v: 300 - 32 - 40 } } };
        }
        const blockIndex = story.dataStream.indexOf(T.CUSTOM_BLOCK);
        const drawing = {
            unitId: 'story-drawing',
            subUnitId: 'story-drawing',
            drawingId: 'logo',
            drawingType: 1,
            layoutType: PositionedObjectLayoutType.WRAP_SQUARE,
            wrapText: WrapTextType.BOTH_SIDES,
            docTransform: {
                angle: 0,
                positionH: { relativeFrom: ObjectRelativeFromH.PAGE, posOffset: 16 },
                positionV: anchorAfterField
                    ? { relativeFrom: ObjectRelativeFromV.PARAGRAPH, posOffset: 0 }
                    : { relativeFrom: ObjectRelativeFromV.PAGE, posOffset: 40 },
                size: { width: 60, height: 80 },
            },
        };
        return { body: { ...story, customBlocks: [{ startIndex: blockIndex, blockId: 'logo' }] }, drawing };
    }

    it('keeps the body that wraps around a drawing of the header', () => {
        const { body, drawing } = drawingStory(false);
        const snapshot: IDocumentData = {
            id: 'story-drawing',
            body: pagesBody(2, () => 'wrapped body text '.repeat(12)),
            headers: { header: { headerId: 'header', body } },
            drawings: { logo: drawing },
            drawingsOrder: ['logo'],
            documentStyle: documentStyle({ pageNumberStart: 99 }),
        };
        const data = expectSameAsTwoPasses(snapshot, StoryRelayout.REUSED);
        const header = data.skeHeaders.get('header')!.get(data.pages[0].headerLayoutKey!)!;
        expect(header.skeDrawings.has('logo')).toBe(true);
        // The body lines beside the drawing start after it.
        const lines = data.pages[0].sections[0].columns[0].lines;
        expect(lines.some((line) => line.divides[0].left > 0 || line.divides.length > 1)).toBe(true);
    });

    it('lays the body out again when a drawing of the header moves with a field that wraps', () => {
        // The drawing hangs from the paragraph after the narrow page count: when the count of the second pass, "10",
        // takes two lines, it moves down.
        const { body, drawing } = drawingStory(true, 'NUMPAGES');
        const snapshot: IDocumentData = {
            id: 'story-drawing-moves',
            body: pagesBody(10, () => 'wrapped body text '.repeat(12)),
            headers: { header: { headerId: 'header', body } },
            drawings: { logo: drawing },
            drawingsOrder: ['logo'],
            documentStyle: documentStyle(),
        };
        expectSameAsTwoPasses(snapshot, StoryRelayout.CHANGED);
    });

    it('does not lay out only the stories when a story has a list', () => {
        const story = fieldStory('PAGE', { paragraphs: ['item'] });
        story.paragraphs![1] = { ...story.paragraphs![1], bullet: { listType: 'BULLET_LIST', listId: 'story-list', nestingLevel: 0 } };
        const snapshot: IDocumentData = {
            id: 'story-list',
            body: pagesBody(2),
            headers: { header: { headerId: 'header', body: story } },
            documentStyle: documentStyle(),
        };
        expectSameAsTwoPasses(snapshot, StoryRelayout.NOT_TRIED);
    });
});
