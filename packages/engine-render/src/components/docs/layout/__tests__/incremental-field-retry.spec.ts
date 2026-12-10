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

import type { ICustomRange, IDocumentBody, IDocumentData } from '@univerjs/core';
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
    TableAlignmentType,
    TableRowHeightRule,
    TableSizeType,
    TableTextWrapType,
    Univer,
} from '@univerjs/core';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { DocumentViewModel } from '../../view-model/document-view-model';
import { DocumentSkeleton } from '../doc-skeleton';
import { FontCache } from '../shaping-engine/font-cache';
import { StoryRelayout } from '../story-relayout';

// What the retry of the page fields did, pass by pass.
const control = vi.hoisted(() => ({ results: [] as number[] }));
vi.mock('../story-relayout', async (importOriginal) => {
    const actual = await importOriginal<typeof import('../story-relayout')>();
    return {
        ...actual,
        layoutStoriesForFieldRetry: (...args: Parameters<typeof actual.layoutStoriesForFieldRetry>) => {
            const result = actual.layoutStoriesForFieldRetry(...args);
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

function normalizeSkeleton(value: unknown, seen = new Set<unknown>()): unknown {
    if (typeof value === 'number' && Object.is(value, -0)) {
        return 0;
    }
    if (value == null || typeof value !== 'object') {
        return value;
    }
    if (seen.has(value)) {
        return '[cycle]';
    }
    seen.add(value);
    try {
        if (value instanceof Map) {
            return [...value.entries()]
                .sort(([left], [right]) => String(left).localeCompare(String(right)))
                .map(([key, entryValue]) => [key, normalizeSkeleton(entryValue, seen)]);
        }
        if (Array.isArray(value)) {
            return value.map((entry) => normalizeSkeleton(entry, seen));
        }
        return Object.fromEntries(
            Object.entries(value)
                .filter(([key]) => key !== 'parent')
                .map(([key, entryValue]) => [key, normalizeSkeleton(entryValue, seen)])
        );
    } finally {
        seen.delete(value);
    }
}

/** A body of one paragraph per page: `count` paragraphs, each after a page break. */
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

/** A story with a field (its cached result `cached`) between `before` and `after`, in a cell of `cellWidth` when given. */
function fieldStory(
    fieldType: 'PAGE' | 'NUMPAGES',
    { before = 'x ', cached = '9', after = ' z', cellWidth = 0, tableId = '' } = {}
): IDocumentBody {
    const fieldText = `${before}${T.CUSTOM_RANGE_START}${cached}${T.CUSTOM_RANGE_END}${after}${T.PARAGRAPH}`;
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
        compatibilitySettings: { compatibilityMode: '15' },
        defaultHeaderId: 'header',
        ...overrides,
    };
}

/**
 * A table of contents whose PAGEREF fields point to headings `filler` lines further on, under a header with a PAGE
 * field: the fields show the pages of the first pass, and the retry of the page fields keeps the body that shows them.
 */
function tableOfContents(entries: number, filler: number): IDocumentData {
    let dataStream = '';
    const customRanges: ICustomRange[] = [];
    for (let n = 1; n <= entries; n++) {
        dataStream += `Chapter ${n} `;
        const start = dataStream.length;
        dataStream += `${T.CUSTOM_RANGE_START}9${T.CUSTOM_RANGE_END}`;
        customRanges.push({ rangeId: `field-${n}`, rangeType: CustomRangeType.FIELD, startIndex: start, endIndex: dataStream.length - 1, properties: { fieldType: 'PAGEREF', instruction: `PAGEREF _Toc${n} \\h` } });
        dataStream += T.PARAGRAPH;
    }
    for (let n = 1; n <= entries; n++) {
        dataStream += Array.from({ length: filler }, (_, k) => `R${n}.${k}${T.PARAGRAPH}`).join('');
        customRanges.push({ rangeId: `bookmark-${n}`, rangeType: CustomRangeType.BOOKMARK, startIndex: dataStream.length, endIndex: dataStream.length, properties: { name: `_Toc${n}` } });
        dataStream += `Title ${n}${T.PARAGRAPH}`;
    }
    dataStream += T.SECTION_BREAK;
    return {
        id: 'table-of-contents',
        body: {
            dataStream,
            paragraphs: [...dataStream.matchAll(/\r/g)].map((match, index) => ({ paragraphId: `p-${index}`, startIndex: match.index! })),
            sectionBreaks: [{ startIndex: dataStream.length - 1, sectionId: 'body' }],
            customRanges,
        },
        headers: { header: { headerId: 'header', body: fieldStory('PAGE') } },
        documentStyle: documentStyle(),
    };
}

interface IIncrementalRun {
    normalized: unknown;
    /** The pages shown after every slice. */
    shown: number[];
    /** How many times the layout started from the first block of the document. */
    passes: number;
    results: number[];
}

function createSkeleton(snapshot: IDocumentData, options?: { isolateIncrementalPublications?: boolean }) {
    const univer = new Univer();
    const locale = univer.__getInjector().get(LocaleService);
    locale.setLocale(LocaleType.EN_US);
    const skeleton = DocumentSkeleton.create(
        univer.__getInjector().createInstance(DocumentViewModel, univer.__getInjector().createInstance(DocumentDataModel, structuredClone(snapshot))),
        locale,
        options
    );
    return { univer, skeleton };
}

function whole(snapshot: IDocumentData) {
    control.results = [];
    const { univer, skeleton } = createSkeleton(snapshot);
    try {
        skeleton.calculate();
        return { normalized: normalizeSkeleton(skeleton.getSkeletonData()), results: [...control.results] };
    } finally {
        skeleton.dispose();
        univer.dispose();
    }
}

/** The incremental layout, one block a slice, with publications shared (the layout Worker) or isolated. */
function incremental(snapshot: IDocumentData, isolateIncrementalPublications: boolean): IIncrementalRun {
    control.results = [];
    const { univer, skeleton } = createSkeleton(snapshot, { isolateIncrementalPublications });
    try {
        const target = skeleton as unknown as { _initializeIncrementalSection: (state: { sectionIndex: number }, ...rest: unknown[]) => void };
        const initialize = target._initializeIncrementalSection.bind(skeleton);
        let passes = 0;
        target._initializeIncrementalSection = (state, ...rest) => {
            passes += state.sectionIndex === 0 ? 1 : 0;
            initialize(state, ...rest);
        };
        const generation = skeleton.startIncrementalLayout({ reason: 'initial', priorityAnchor: 0, reuseUnaffectedTail: true });
        const shown: number[] = [];
        for (let slice = 0; slice < 10_000; slice++) {
            const progress = skeleton.stepIncrementalLayout(generation, 0, 1);
            shown.push(skeleton.getSkeletonData()?.pages.length ?? 0);
            if (progress.complete) {
                break;
            }
        }
        return {
            normalized: normalizeSkeleton(skeleton.getSkeletonData()),
            shown,
            passes,
            results: [...control.results],
        };
    } finally {
        skeleton.dispose();
        univer.dispose();
    }
}

/** The incremental layout ends with the skeleton of calculate(), with the passes calculate() makes. */
function expectSameAsWhole(snapshot: IDocumentData, expected: StoryRelayout) {
    const reference = whole(snapshot);
    expect(reference.results).toEqual([expected]);
    for (const isolated of [false, true]) {
        const run = incremental(snapshot, isolated);
        expect(run.results).toEqual([expected]);
        expect(run.passes).toBe(expected === StoryRelayout.REUSED ? 1 : 2);
        expect(run.normalized).toEqual(reference.normalized);
        // No slice shows fewer pages than the one before it.
        expect(run.shown.every((count, index) => index === 0 || count >= run.shown[index - 1])).toBe(true);
    }
}

describe('incremental layout of a document with page fields', () => {
    let measure: ReturnType<typeof mockCanvasTextMetrics>;
    beforeEach(() => {
        measure = mockCanvasTextMetrics(11, 8);
    });
    afterEach(() => {
        measure.mockRestore();
    });

    it('keeps the body when the stories take the same room, in one pass', () => {
        expectSameAsWhole({
            id: 'wide-page-field',
            body: pagesBody(6),
            headers: { header: { headerId: 'header', body: fieldStory('PAGE') } },
            documentStyle: documentStyle({ pageNumberStart: 97 }),
        }, StoryRelayout.REUSED);
    });

    it('keeps the body with NUMPAGES, which knows the page count only after the first pass', () => {
        expectSameAsWhole({
            id: 'page-count-story',
            body: pagesBody(5),
            headers: { header: { headerId: 'header', body: fieldStory('PAGE') } },
            footers: { footer: { footerId: 'footer', body: fieldStory('NUMPAGES', { before: 'of ', cached: '999' }) } },
            documentStyle: documentStyle({ defaultFooterId: 'footer' }),
        }, StoryRelayout.REUSED);
    });

    it('lays the body out again, as calculate() does, when a page field in a narrow cell wraps at three digits', () => {
        expectSameAsWhole({
            id: 'narrow-page-field',
            tableSource: { cell: narrowTable('cell', 48) },
            body: pagesBody(3),
            headers: { header: { headerId: 'header', body: fieldStory('PAGE', { cellWidth: 48, tableId: 'cell' }) } },
            documentStyle: documentStyle({ pageNumberStart: 98, pageSize: { width: 80, height: 400 }, marginTop: 10 }),
        }, StoryRelayout.CHANGED);
    });

    it('shows the pages of the first pass until the pass laid out again for a page count ends', () => {
        // "x 9 z" fills the 40 px cell with the cached count; the count of the ten pages, "10", wraps on every page:
        // the second pass lays the body out again, and the pages the first one showed stay on the screen.
        const snapshot: IDocumentData = {
            id: 'narrow-page-count',
            tableSource: { cell: narrowTable('cell', 40) },
            body: pagesBody(10),
            headers: { header: { headerId: 'header', body: fieldStory('NUMPAGES', { cellWidth: 40, tableId: 'cell' }) } },
            documentStyle: documentStyle({ pageSize: { width: 80, height: 400 }, marginTop: 10 }),
        };
        expectSameAsWhole(snapshot, StoryRelayout.CHANGED);
        expect(Math.max(...incremental(snapshot, true).shown)).toBe(10);
    });

    it('keeps the page numbers a table of contents shows in place, as calculate() does', () => {
        // The PAGEREF fields change from the saved "9" to the pages of their headings in the body laid out once: the
        // digits change in place, and the header's page field changes only the stories.
        expectSameAsWhole(tableOfContents(4, 30), StoryRelayout.REUSED);
    });
});
