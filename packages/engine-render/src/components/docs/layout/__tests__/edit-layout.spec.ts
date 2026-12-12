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

import type { IDocumentData, ITable } from '@univerjs/core';
import {
    BooleanNumber,
    CustomRangeType,
    DataStreamTreeTokenType,
    DocumentDataModel,
    DocumentFlavor,
    JSONX,
    LocaleService,
    LocaleType,
    ObjectRelativeFromH,
    ObjectRelativeFromV,
    PresetListType,
    SpacingRule,
    TableAlignmentType,
    TableLayoutType,
    TableRowHeightRule,
    TableSizeType,
    TableTextWrapType,
    TextX,
    TextXActionType,
    Univer,
} from '@univerjs/core';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { DocumentLayoutSession } from '../../../../worker-layout';
import { DocumentViewModel } from '../../view-model/document-view-model';
import { DocumentSkeleton, shiftPageCharacterOffsets } from '../doc-skeleton';
import { FontCache } from '../shaping-engine/font-cache';

const T = DataStreamTreeTokenType;
const P = T.PARAGRAPH;

function normalize(value: unknown, seen = new Set<unknown>()): unknown {
    if (value == null || typeof value !== 'object') {
        return typeof value === 'number' && Object.is(value, -0) ? 0 : value;
    }
    if (seen.has(value)) {
        return '[cycle]';
    }
    seen.add(value);
    try {
        if (value instanceof Map) {
            return [...value.entries()].map(([key, entry]) => [key, normalize(entry, seen)]);
        }
        if (Array.isArray(value)) {
            return value.map((entry) => normalize(entry, seen));
        }
        return Object.fromEntries(Object.entries(value).filter(([key]) => key !== 'parent').map(([key, entry]) => [key, normalize(entry, seen)]));
    } finally {
        seen.delete(value);
    }
}

/** A paragraph, a table of `rows` rows of `lines` lines each (the first `header` rows repeat), and a paragraph after it. */
function document(rows: number, lines: (row: number) => number, header = 0, cantSplit = false, bullets = false): IDocumentData {
    const margin = { start: { v: 4 }, end: { v: 4 }, top: { v: 0 }, bottom: { v: 0 } };
    const border = { color: { rgb: '#000000' }, width: { v: 1 }, dashStyle: 1 };
    const table = `${T.TABLE_START}${Array.from({ length: rows }, (_, row) =>
        `${T.TABLE_ROW_START}${T.TABLE_CELL_START}${Array.from({ length: lines(row) }, (_, line) => `r${row}l${line}${P}`).join('')}${T.SECTION_BREAK}${T.TABLE_CELL_END}${T.TABLE_ROW_END}`).join('')}${T.TABLE_END}`;
    const before = `Before${P}`;
    const dataStream = `${before}${table}After${P}${T.SECTION_BREAK}`;
    const source = {
        tableId: 't',
        align: TableAlignmentType.START,
        indent: { v: 0 },
        textWrap: TableTextWrapType.NONE,
        position: { positionH: { relativeFrom: ObjectRelativeFromH.PAGE }, positionV: { relativeFrom: ObjectRelativeFromV.PAGE } },
        dist: { distT: 0, distB: 0, distL: 0, distR: 0 },
        size: { type: TableSizeType.SPECIFIED, width: { v: 300 } },
        layout: TableLayoutType.FIXED,
        cellMargin: margin,
        tableColumns: [{ size: { type: TableSizeType.SPECIFIED, width: { v: 300 } } }],
        tableRows: Array.from({ length: rows }, (_, row) => ({
            cantSplit: cantSplit ? BooleanNumber.TRUE : BooleanNumber.FALSE,
            ...(row < header ? { isFirstRow: BooleanNumber.TRUE, repeatHeaderRow: BooleanNumber.TRUE } : {}),
            trHeight: { hRule: TableRowHeightRule.AUTO, val: { v: 0 } },
            tableCells: [{ margin, borderTop: border, borderBottom: border, borderLeft: border, borderRight: border }],
        })),
    } as unknown as ITable;
    return {
        id: 'table-rows',
        body: {
            dataStream,
            paragraphs: Array.from(dataStream).flatMap((token, startIndex) => token === P
                ? [{
                    startIndex,
                    paragraphId: `p-${startIndex}`,
                    paragraphStyle: { lineSpacing: 16, spacingRule: SpacingRule.EXACT, snapToGrid: BooleanNumber.FALSE },
                    ...(bullets && startIndex > before.length && startIndex < before.length + table.length
                        ? { bullet: { listType: PresetListType.ORDER_LIST, listId: 'cells', nestingLevel: startIndex % 2 } }
                        : {}),
                }]
                : []),
            sectionBreaks: Array.from(dataStream).flatMap((token, startIndex) => token === T.SECTION_BREAK ? [{ startIndex, sectionId: `s-${startIndex}` }] : []),
            tables: [{ tableId: 't', startIndex: before.length, endIndex: before.length + table.length }],
        },
        tableSource: { t: source },
        documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, textStyle: { ff: 'Arial', fs: 11 }, pageSize: { width: 400, height: 220 }, marginLeft: 20, marginRight: 20, marginTop: 20, marginBottom: 20 },
    };
}

/** The document with `text` inserted at `offset`, and the edit as the layout receives it. */
function insert(snapshot: IDocumentData, offset: number, text: string) {
    const next = structuredClone(snapshot);
    const body = next.body!;
    body.dataStream = `${body.dataStream.slice(0, offset)}${text}${body.dataStream.slice(offset)}`;
    const shift = <V extends { startIndex: number }>(items: V[] | undefined) => items?.forEach((item) => {
        if (item.startIndex >= offset) {
            item.startIndex += text.length;
        }
    });
    shift(body.paragraphs);
    shift(body.sectionBreaks);
    for (const range of body.customRanges ?? []) {
        if (range.startIndex >= offset) {
            range.startIndex += text.length;
            range.endIndex += text.length;
        }
    }
    for (const table of body.tables ?? []) {
        if (table.startIndex >= offset) {
            table.startIndex += text.length;
        }
        if (table.endIndex > offset) {
            table.endIndex += text.length;
        }
    }
    return { next, invalidation: { oldStart: offset, oldEnd: offset, newEnd: offset + text.length } };
}

/** The document with `lines` paragraphs of text at its end, after the table. */
function withText(snapshot: IDocumentData, lines: number): IDocumentData {
    const long = { ...snapshot, body: { ...snapshot.body! } };
    const extra = Array.from({ length: lines }, (_, line) => `line ${line} of the text${P}`).join('');
    const stream = long.body.dataStream;
    const end = stream.length - 1;
    long.body.dataStream = `${stream.slice(0, end)}${extra}${stream.slice(end)}`;
    long.body.paragraphs = [
        ...(long.body.paragraphs ?? []),
        ...Array.from(extra).flatMap((token, index) => token === P
            ? [{ startIndex: end + index, paragraphId: `x-${index}`, paragraphStyle: long.body.paragraphs![0].paragraphStyle }]
            : []),
    ];
    long.body.sectionBreaks = [{ startIndex: long.body.dataStream.length - 1, sectionId: 's' }];
    return long;
}

/** The document with a header that shows the page number in a field (its saved value: 9). */
function withPageHeader(snapshot: IDocumentData, fieldType = 'PAGE'): IDocumentData {
    const dataStream = `page ${T.CUSTOM_RANGE_START}9${T.CUSTOM_RANGE_END}${P}${T.SECTION_BREAK}`;
    return {
        ...snapshot,
        headers: {
            header: {
                headerId: 'header',
                body: {
                    dataStream,
                    paragraphs: [{ startIndex: dataStream.indexOf(P), paragraphId: 'h-p' }],
                    sectionBreaks: [{ startIndex: dataStream.length - 1, sectionId: 'h-s' }],
                    customRanges: [{ rangeId: 'page', rangeType: CustomRangeType.FIELD, startIndex: 5, endIndex: 7, wholeEntity: false, properties: { fieldType } }],
                },
            },
        },
        documentStyle: { ...snapshot.documentStyle, defaultHeaderId: 'header', marginHeader: 4 },
    };
}

/** The document with `count` paragraphs added before the text `before`, and the edit as the layout receives it. */
function addLines(snapshot: IDocumentData, before: string, count: number) {
    const offset = snapshot.body!.dataStream.indexOf(before);
    const added = Array.from({ length: count }, (_, line) => `added ${line} with words${P}`).join('');
    const { next, invalidation } = insert(snapshot, offset, added);
    next.body!.paragraphs!.push(...Array.from(added).flatMap((token, index) => token === P
        ? [{ startIndex: offset + index, paragraphId: `a-${index}`, paragraphStyle: next.body!.paragraphs![0].paragraphStyle }]
        : []));
    next.body!.paragraphs!.sort((a, b) => a.startIndex - b.startIndex);
    return { next, invalidation, offset };
}

/** A table of contents of `entries` PAGEREF fields to the headings that follow, each after `filler` lines. */
function tableOfContents(entries: number, filler: number) {
    let dataStream = '';
    const customRanges: NonNullable<IDocumentData['body']>['customRanges'] = [];
    for (let n = 1; n <= entries; n++) {
        dataStream += `Capitolo ${n} `;
        const start = dataStream.length;
        dataStream += `${T.CUSTOM_RANGE_START}9${T.CUSTOM_RANGE_END}`;
        customRanges.push({ rangeId: `field-${n}`, rangeType: CustomRangeType.FIELD, startIndex: start, endIndex: dataStream.length - 1, properties: { fieldType: 'PAGEREF', instruction: `PAGEREF _Toc${n} \\h` } });
        dataStream += P;
    }
    for (let n = 1; n <= entries; n++) {
        dataStream += Array.from({ length: filler }, (_, k) => `R${n}.${k}${P}`).join('');
        customRanges.push({ rangeId: `bookmark-${n}`, rangeType: CustomRangeType.BOOKMARK, startIndex: dataStream.length, endIndex: dataStream.length, properties: { name: `_Toc${n}` } });
        dataStream += `Titolo ${n}${P}`;
    }
    dataStream += T.SECTION_BREAK;
    const base = document(1, () => 1);
    const snapshot: IDocumentData = {
        ...base,
        body: {
            dataStream,
            paragraphs: Array.from(dataStream).flatMap((token, startIndex) => token === P
                ? [{ startIndex, paragraphId: `p-${startIndex}`, paragraphStyle: base.body!.paragraphs![0].paragraphStyle }]
                : []),
            sectionBreaks: [{ startIndex: dataStream.length - 1, sectionId: 's' }],
            customRanges,
        },
        tableSource: {},
    };
    return { snapshot, dataStream };
}

describe('the layout of an edit', () => {
    let univer: Univer;
    let locale: LocaleService;
    beforeEach(() => {
        Reflect.set(FontCache, '_context', null);
        FontCache.invalidateMetrics(() => true);
        vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
            font: '',
            measureText(this: CanvasRenderingContext2D, value: string) {
                return { width: value.length * 4, fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2, actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2 };
            },
        } as unknown as CanvasRenderingContext2D);
        univer = new Univer();
        locale = univer.__getInjector().get(LocaleService);
        locale.setLocale(LocaleType.EN_US);
    });
    afterEach(() => {
        univer.dispose();
        vi.restoreAllMocks();
    });

    const skeletonOf = (snapshot: IDocumentData) =>
        DocumentSkeleton.create(new DocumentViewModel(new DocumentDataModel(structuredClone(snapshot))), locale, { isolateIncrementalPublications: false });

    /** Lays the edit out as the Worker does, and returns the pages laid out again. */
    function edit(skeleton: DocumentSkeleton, next: IDocumentData, invalidation: { oldStart: number; oldEnd: number; newEnd: number }) {
        const before = new Set(skeleton.getSkeletonData()!.pages);
        skeleton.getViewModel().reset(new DocumentDataModel(structuredClone(next)));
        const generation = skeleton.startIncrementalLayout({ reason: 'edit', anchor: invalidation.oldStart, priorityAnchor: invalidation.newEnd, invalidation });
        expect(skeleton.getLayoutMap()).toBeNull();
        let progress = skeleton.stepIncrementalLayout(generation, 0, 1);
        for (let slice = 0; slice < 10_000 && !progress.complete; slice++) {
            progress = skeleton.stepIncrementalLayout(generation, 0, 1);
        }
        expect(progress.complete).toBe(true);
        return skeleton.getSkeletonData()!.pages.filter((page) => !before.has(page)).length;
    }

    const text = (lines: number) => Array.from({ length: lines }, (_, line) => `line ${line} of the text${P}`).join('');

    for (const [name, snapshot, at] of [
        ['a paragraph in the middle of the text', document(1, () => 1), (stream: string) => stream.indexOf('After')],
        ['a cell of a table of many pages', document(60, () => 1), (stream: string) => stream.indexOf('r30l0')],
        ['a cell of rows that split across pages', document(30, (row) => 1 + (row % 4)), (stream: string) => stream.indexOf('r15l1')],
        ['a cell of repeated header rows', document(50, (row) => 1 + (row % 2), 2), (stream: string) => stream.indexOf('r25l0')],
        ['the start of the document', document(60, () => 1), () => 0],
        ['a paragraph, with a page number in the header', withPageHeader(document(1, () => 1)), (stream: string) => stream.indexOf('After')],
    ] as const) {
        it(`ends as calculate() of the edited document after an edit in ${name}, laying out few pages`, () => {
            const long = { ...snapshot, body: { ...snapshot.body! } };
            // text after the table, so that the edit has pages after it to meet
            const extra = text(120);
            const stream = long.body.dataStream;
            const end = stream.length - 1;
            long.body.dataStream = `${stream.slice(0, end)}${extra}${stream.slice(end)}`;
            long.body.paragraphs = [
                ...(long.body.paragraphs ?? []),
                ...Array.from(extra).flatMap((token, index) => token === P
                    ? [{ startIndex: end + index, paragraphId: `x-${index}`, paragraphStyle: long.body.paragraphs![0].paragraphStyle }]
                    : []),
            ];
            long.body.sectionBreaks = [{ startIndex: long.body.dataStream.length - 1, sectionId: 's' }];
            const skeleton = skeletonOf(long);
            skeleton.calculate();
            const pageCount = skeleton.getSkeletonData()!.pages.length;
            const offset = at(long.body.dataStream);
            const { next, invalidation } = insert(long, offset, 'xyz ');
            const relaid = edit(skeleton, next, invalidation);
            const fresh = skeletonOf(next);
            fresh.calculate();
            expect(normalize(skeleton.getSkeletonData()!.pages)).toEqual(normalize(fresh.getSkeletonData()!.pages));
            expect(skeleton.getLayoutMap()).toEqual(fresh.getLayoutMap());
            if (offset > 0) {
                expect(relaid).toBeLessThan(pageCount / 2);
            }
            // and the old recalculate(): calculate() on the same skeleton
            const again = skeletonOf(long);
            again.calculate();
            again.getViewModel().reset(new DocumentDataModel(structuredClone(next)));
            again.makeDirty(true);
            again.calculate();
            expect(normalize(again.getSkeletonData()!.pages)).toEqual(normalize(fresh.getSkeletonData()!.pages));
            for (const target of [skeleton, fresh, again]) {
                target.dispose();
            }
        });
    }

    it('meets the layout before when the edit changed the paragraphs of the document in place, lists counted', () => {
        // The Worker applies an edit to its model: the paragraphs the layout before counted in its lists are the
        // objects of the document, with their new offsets already.
        const snapshot = withText(document(40, (row) => 1 + (row % 2), 0, false, true), 120);
        const model = new DocumentDataModel(structuredClone(snapshot));
        const skeleton = DocumentSkeleton.create(new DocumentViewModel(model), locale, { isolateIncrementalPublications: false });
        skeleton.calculate();
        const pages = skeleton.getSkeletonData()!.pages;
        const offset = snapshot.body!.dataStream.indexOf('r10l0');
        const textX = new TextX();
        textX.push({ t: TextXActionType.RETAIN, len: offset });
        textX.push({ t: TextXActionType.INSERT, len: 1, body: { dataStream: 'x' } });
        model.apply(JSONX.getInstance().editOp(textX.serialize(), ['body']));
        skeleton.getViewModel().reset(model);
        const before = new Set(pages);
        const invalidation = { oldStart: offset, oldEnd: offset, newEnd: offset + 1 };
        const generation = skeleton.startIncrementalLayout({ reason: 'edit', anchor: offset, priorityAnchor: offset + 1, invalidation });
        let progress = skeleton.stepIncrementalLayout(generation, 0, 1);
        for (let slice = 0; slice < 10_000 && !progress.complete; slice++) {
            progress = skeleton.stepIncrementalLayout(generation, 0, 1);
        }
        const fresh = skeletonOf(model.getSnapshot());
        fresh.calculate();
        const data = skeleton.getSkeletonData()!;
        expect(normalize(data.pages)).toEqual(normalize(fresh.getSkeletonData()!.pages));
        expect(skeleton.getLayoutMap()).toEqual(fresh.getLayoutMap());
        expect(data.pages.filter((page) => !before.has(page)).length).toBeLessThan(data.pages.length / 2);
        skeleton.dispose();
        fresh.dispose();
    });

    it('ends as calculate() after a row inserted in a table of many pages', () => {
        const snapshot = withText(document(60, (row) => 1 + (row % 2)), 120);
        const skeleton = skeletonOf(snapshot);
        skeleton.calculate();
        const stream = snapshot.body!.dataStream;
        const rowStart = stream.lastIndexOf(T.TABLE_ROW_START, stream.indexOf('r30l0'));
        const rowEnd = stream.indexOf(T.TABLE_ROW_END, rowStart);
        const rowText = stream.slice(rowStart, rowEnd + 1);
        const { next } = insert(snapshot, rowStart, rowText);
        // the paragraphs and the section break of the new row
        const body = next.body!;
        for (let index = 0; index < rowText.length; index++) {
            if (rowText[index] === P) {
                body.paragraphs!.push({ ...structuredClone(body.paragraphs![0]), startIndex: rowStart + index, paragraphId: `n-${index}` });
            } else if (rowText[index] === T.SECTION_BREAK) {
                body.sectionBreaks!.push({ startIndex: rowStart + index, sectionId: `n-${index}` });
            }
        }
        body.paragraphs!.sort((a, b) => a.startIndex - b.startIndex);
        body.sectionBreaks!.sort((a, b) => a.startIndex - b.startIndex);
        next.tableSource!.t.tableRows.splice(30, 0, structuredClone(next.tableSource!.t.tableRows[30]));
        // as docs-ui gives it: the text, merged with the range of the table whose source changed
        const table = snapshot.body!.tables![0];
        const invalidation = { oldStart: table.startIndex, oldEnd: table.endIndex + 1, newEnd: table.endIndex + 1 + rowText.length };
        edit(skeleton, next, invalidation);
        const fresh = skeletonOf(next);
        fresh.calculate();
        expect(normalize(skeleton.getSkeletonData()!.pages)).toEqual(normalize(fresh.getSkeletonData()!.pages));
        expect(skeleton.getLayoutMap()).toEqual(fresh.getLayoutMap());
        skeleton.dispose();
        fresh.dispose();
    });

    for (const lines of [11, 22]) {
        it(`meets the layout before when the edit adds pages (${lines} lines), with the numbers of the pages after shifted`, () => {
            const snapshot = withPageHeader(withText(document(1, () => 1), 300));
            const skeleton = skeletonOf(snapshot);
            skeleton.calculate();
            const count = skeleton.getSkeletonData()!.pages.length;
            const offset = snapshot.body!.dataStream.indexOf('line 40 of');
            const added = Array.from({ length: lines }, (_, line) => `added ${line}${P}`).join('');
            const { next, invalidation } = insert(snapshot, offset, added);
            next.body!.paragraphs!.push(...Array.from(added).flatMap((token, index) => token === P
                ? [{ startIndex: offset + index, paragraphId: `a-${index}`, paragraphStyle: next.body!.paragraphs![0].paragraphStyle }]
                : []));
            next.body!.paragraphs!.sort((a, b) => a.startIndex - b.startIndex);
            const relaid = edit(skeleton, next, invalidation);
            const fresh = skeletonOf(next);
            fresh.calculate();
            const pages = skeleton.getSkeletonData()!.pages;
            expect(pages.length).toBeGreaterThan(count);
            expect(normalize(pages)).toEqual(normalize(fresh.getSkeletonData()!.pages));
            expect(normalize([...skeleton.getSkeletonData()!.skeHeaders])).toEqual(normalize([...fresh.getSkeletonData()!.skeHeaders]));
            expect(skeleton.getLayoutMap()).toEqual(fresh.getLayoutMap());
            expect(relaid).toBeLessThan(pages.length / 2);
            skeleton.dispose();
            fresh.dispose();
        });
    }

    for (const fieldType of ['', 'NUMPAGES']) {
        it(`shows the page of the edit as calculate() lays it out, in the interaction window of the page (${fieldType || 'no field'})`, () => {
        // The page lays out the edit up to its page (isolated publications, the default), then shows that page: with
        // the page count of the layout before in its stories, not the value the file saved.
            const snapshot = fieldType ? withPageHeader(withText(document(60, () => 1), 120), fieldType) : withText(document(60, () => 1), 120);
            const skeleton = DocumentSkeleton.create(new DocumentViewModel(new DocumentDataModel(structuredClone(snapshot))), locale);
            skeleton.calculate();
            const offset = snapshot.body!.dataStream.indexOf('line 60 of');
            const { next, invalidation } = insert(snapshot, offset, 'xyz ');
            skeleton.getViewModel().reset(new DocumentDataModel(structuredClone(next)));
            const generation = skeleton.startIncrementalLayout({ reason: 'edit', anchor: offset, priorityAnchor: offset + 4, invalidation, reuseUnaffectedTail: false });
            let progress = skeleton.stepIncrementalLayout(generation, 12);
            for (let slice = 0; slice < 10_000 && !progress.didPublishAnchor && !progress.complete; slice++) {
                progress = skeleton.stepIncrementalLayout(generation, 12);
            }
            const shown = skeleton.getSkeletonData();
            expect(shown).not.toBeNull();
            const fresh = skeletonOf(next);
            fresh.calculate();
            const index = fresh.getSkeletonData()!.pages.findIndex((page) => page.st <= offset + 4 && offset + 4 <= page.ed);
            expect(normalize(shown!.pages[index])).toEqual(normalize(fresh.getSkeletonData()!.pages[index]));
            skeleton.dispose();
            fresh.dispose();
        });
    }

    it('keeps the range of the divides without glyphs of the pages it takes from the layout before', () => {
        // Text that goes around a picture leaves, on a side without room, a divide without glyphs: updateBlockIndex
        // never gives it a range (verifica3-v4-varchi of the corpus, page 2). Shifting it made it another page.
        const skeleton = skeletonOf(withText(document(1, () => 1), 40));
        skeleton.calculate();
        const page = skeleton.getSkeletonData()!.pages[1];
        const line = page.sections[0].columns[0].lines[0];
        const empty = { ...line.divides[0], glyphGroup: [], st: 0, ed: 0 };
        line.divides.unshift(empty);
        const { st, ed } = line.divides[1];
        shiftPageCharacterOffsets(page, 3);
        expect([empty.st, empty.ed]).toEqual([0, 0]);
        expect([line.divides[1].st, line.divides[1].ed]).toEqual([st + 3, ed + 3]);
        skeleton.dispose();
    });

    for (const [at, lines] of [['R1.0', 30], ['R3.0', 30], ['R3.0', 300]] as const) {
        it(`costs no more than a layout of the edited document from its start when the edit moves pages of bookmarks (${lines} lines at ${at})`, () => {
        // A table of contents whose PAGEREF fields show the pages of headings: lines added before the headings move
        // them, and the end of the layout lays the document out again for the new pages, as calculate() does. That
        // pass publishes nothing before its end; looking at every slice for the page of the anchor in it copied all
        // its pages again and again.
            const entries = 4;
            let dataStream = '';
            const customRanges: NonNullable<IDocumentData['body']>['customRanges'] = [];
            for (let n = 1; n <= entries; n++) {
                dataStream += `Capitolo ${n} `;
                const start = dataStream.length;
                dataStream += `${T.CUSTOM_RANGE_START}9${T.CUSTOM_RANGE_END}`;
                customRanges.push({ rangeId: `field-${n}`, rangeType: CustomRangeType.FIELD, startIndex: start, endIndex: dataStream.length - 1, properties: { fieldType: 'PAGEREF', instruction: `PAGEREF _Toc${n} \\h` } });
                dataStream += P;
            }
            for (let n = 1; n <= entries; n++) {
                dataStream += Array.from({ length: 300 }, (_, k) => `R${n}.${k}${P}`).join('');
                customRanges.push({ rangeId: `bookmark-${n}`, rangeType: CustomRangeType.BOOKMARK, startIndex: dataStream.length, endIndex: dataStream.length, properties: { name: `_Toc${n}` } });
                dataStream += `Titolo ${n}${P}`;
            }
            dataStream += T.SECTION_BREAK;
            const base = document(1, () => 1);
            const snapshot: IDocumentData = {
                ...base,
                body: {
                    dataStream,
                    paragraphs: Array.from(dataStream).flatMap((token, startIndex) => token === P
                        ? [{ startIndex, paragraphId: `p-${startIndex}`, paragraphStyle: base.body!.paragraphs![0].paragraphStyle }]
                        : []),
                    sectionBreaks: [{ startIndex: dataStream.length - 1, sectionId: 's' }],
                    customRanges,
                },
                tableSource: {},
            };
            const layoutSteps = (skeleton: DocumentSkeleton, generation: number) => {
                const started = performance.now();
                let progress = skeleton.stepIncrementalLayout(generation, 0, 1);
                for (let slice = 0; slice < 100_000 && !progress.complete; slice++) {
                    progress = skeleton.stepIncrementalLayout(generation, 0, 1);
                }
                expect(progress.complete).toBe(true);
                return performance.now() - started;
            };
            const skeleton = skeletonOf(snapshot);
            skeleton.calculate();
            const offset = dataStream.indexOf(at);
            const added = Array.from({ length: lines }, (_, line) => `added ${line}${P}`).join('');
            const { next, invalidation } = insert(snapshot, offset, added);
            next.body!.paragraphs!.push(...Array.from(added).flatMap((token, index) => token === P
                ? [{ startIndex: offset + index, paragraphId: `a-${index}`, paragraphStyle: next.body!.paragraphs![0].paragraphStyle }]
                : []));
            next.body!.paragraphs!.sort((a, b) => a.startIndex - b.startIndex);
            skeleton.getViewModel().reset(new DocumentDataModel(structuredClone(next)));
            const finishes = vi.spyOn(DocumentSkeleton.prototype as unknown as { _finishIncrementalLayout: () => void }, '_finishIncrementalLayout');
            const advances = vi.spyOn(DocumentSkeleton.prototype as unknown as { _advanceIncrementalLayout: () => void }, '_advanceIncrementalLayout');
            const editMs = layoutSteps(skeleton, skeleton.startIncrementalLayout({ reason: 'edit', anchor: offset, priorityAnchor: invalidation.newEnd, invalidation }));
            const editPasses = finishes.mock.calls.length;
            const editBlocks = advances.mock.calls.length;
            finishes.mockClear();
            advances.mockClear();
            const scratch = skeletonOf(next);
            const scratchMs = layoutSteps(scratch, scratch.startIncrementalLayout({ reason: 'initial' }));
        // the passes and the blocks of a layout from the start of the edited document, and no more
            expect(editPasses).toBeLessThanOrEqual(finishes.mock.calls.length);
            expect(editBlocks).toBeLessThanOrEqual(advances.mock.calls.length);
            const fresh = skeletonOf(next);
            fresh.calculate();
            expect(normalize(skeleton.getSkeletonData()!.pages)).toEqual(normalize(fresh.getSkeletonData()!.pages));
            expect(skeleton.getSkeletonData()!.pages.length).toBeGreaterThan(40);
            expect(editMs).toBeLessThan(scratchMs * 1.5 + 200);
            for (const target of [skeleton, scratch, fresh]) {
                target.dispose();
            }
        });
    }

    it('keeps the note references of the pages it shows while the page lays an edit out (isolated publications)', () => {
        // The page publishes copies of the pages of the layout before, their offsets shifted by the edit, until it
        // has laid them out: the copies shared the notes of the pages they copy, and each publication shifted them.
        const lines = Array.from({ length: 120 }, (_, line) => `line ${line}${line % 15 === 3 ? '\uFFFC' : ''}${P}`).join('');
        const dataStream = `${lines}${T.SECTION_BREAK}`;
        const references = Array.from(dataStream).flatMap((token, startIndex) => token === '\uFFFC' ? [startIndex] : []);
        const base = document(1, () => 1);
        const noteBody = `A note.${P}${T.SECTION_BREAK}`;
        const snapshot: IDocumentData = {
            ...base,
            body: {
                dataStream,
                paragraphs: Array.from(dataStream).flatMap((token, startIndex) => token === P
                    ? [{ startIndex, paragraphId: `p-${startIndex}`, paragraphStyle: base.body!.paragraphs![0].paragraphStyle }]
                    : []),
                sectionBreaks: [{ startIndex: dataStream.length - 1, sectionId: 's' }],
                customRanges: references.map((startIndex, index) => ({ rangeId: `reference-${index}`, rangeType: CustomRangeType.FOOTNOTE, startIndex, endIndex: startIndex, wholeEntity: true, properties: { noteId: `note-${index}` } })),
            },
            tableSource: {},
            notes: Object.fromEntries(references.map((_, index) => [`note-${index}`, {
                type: 'footnote' as const,
                noteId: `note-${index}`,
                body: { dataStream: noteBody, paragraphs: [{ startIndex: noteBody.indexOf(P), paragraphId: `n-${index}` }], sectionBreaks: [{ startIndex: noteBody.length - 1, sectionId: `ns-${index}` }] },
            }])),
        } as IDocumentData;
        const skeleton = DocumentSkeleton.create(new DocumentViewModel(new DocumentDataModel(structuredClone(snapshot))), locale);
        skeleton.calculate();
        expect(skeleton.getSkeletonData()!.pages.filter((page) => page.notes?.length).length).toBeGreaterThan(4);
        const { next, invalidation } = insert(snapshot, 0, 'x');
        for (const range of next.body!.customRanges ?? []) {
            expect(range.startIndex).toBe(snapshot.body!.customRanges!.find((item) => item.rangeId === range.rangeId)!.startIndex + 1);
        }
        skeleton.getViewModel().reset(new DocumentDataModel(structuredClone(next)));
        const generation = skeleton.startIncrementalLayout({ reason: 'edit', anchor: 0, priorityAnchor: 1, invalidation, reuseUnaffectedTail: false });
        let progress = skeleton.stepIncrementalLayout(generation, 0, 1);
        for (let slice = 0; slice < 10_000 && !progress.complete; slice++) {
            progress = skeleton.stepIncrementalLayout(generation, 0, 1);
        }
        const fresh = skeletonOf(next);
        fresh.calculate();
        const notesOf = (target: DocumentSkeleton) => target.getSkeletonData()!.pages.map((page) => (page.notes ?? []).map((note) => note.referenceIndex));
        expect(notesOf(skeleton)).toEqual(notesOf(fresh));
        expect(normalize(skeleton.getSkeletonData()!.pages)).toEqual(normalize(fresh.getSkeletonData()!.pages));
        skeleton.dispose();
        fresh.dispose();
    });

    for (const isolate of [false, true]) {
        it(`gives the map of calculate() after an edit before every paragraph of a list (isolated: ${isolate})`, () => {
            // The layout of an edit took the counters of the lists from the layout before, filtered to the paragraphs
            // before it: a list all of whose paragraphs come after it showed as counted with nothing in it.
            const base = withText(document(1, () => 1), 80);
            let snapshot: IDocumentData = {
                ...base,
                body: {
                    ...base.body!,
                    paragraphs: base.body!.paragraphs!.map((paragraph, index, all) => index >= all.length - 30
                        ? { ...paragraph, bullet: { listType: PresetListType.ORDER_LIST, listId: 'late', nestingLevel: 0 } }
                        : paragraph),
                },
            };
            const skeleton = DocumentSkeleton.create(new DocumentViewModel(new DocumentDataModel(structuredClone(snapshot))), locale, { isolateIncrementalPublications: isolate });
            skeleton.calculate();
            // the first paragraph of the document, and the first of a page without tables (the page keeps its tail)
            for (const offset of [0, skeleton.getSkeletonData()!.pages[3].st]) {
                const { next, invalidation } = insert(snapshot, offset, 'x');
                skeleton.getViewModel().reset(new DocumentDataModel(structuredClone(next)));
                const generation = skeleton.startIncrementalLayout({ reason: 'edit', anchor: offset, priorityAnchor: offset + 1, invalidation, reuseUnaffectedTail: false });
                let progress = skeleton.stepIncrementalLayout(generation, 0, 1);
                for (let slice = 0; slice < 10_000 && !progress.complete; slice++) {
                    progress = skeleton.stepIncrementalLayout(generation, 0, 1);
                }
                const fresh = skeletonOf(next);
                fresh.calculate();
                expect(normalize(skeleton.getSkeletonData()!.pages)).toEqual(normalize(fresh.getSkeletonData()!.pages));
                expect(skeleton.getLayoutMap()).toEqual(fresh.getLayoutMap());
                fresh.dispose();
                snapshot = next;
            }
            skeleton.dispose();
        });
    }

    for (const isolate of [false, true]) {
        it(`publishes the page an edit moved the caret onto once it is laid out (isolated: ${isolate})`, () => {
            // Lines added at the foot of a page move the caret onto the next page, still laid out: publishing it
            // finalized it while lines still came onto it, and it ended after the lines it had.
            const snapshot = withText(document(1, () => 1), 400);
            const skeleton = DocumentSkeleton.create(new DocumentViewModel(new DocumentDataModel(structuredClone(snapshot))), locale, { isolateIncrementalPublications: isolate });
            skeleton.calculate();
            const { next, invalidation, offset } = addLines(snapshot, 'line 40 of', 4);
            skeleton.getViewModel().reset(new DocumentDataModel(structuredClone(next)));
            const generation = skeleton.startIncrementalLayout({ reason: 'edit', anchor: offset, priorityAnchor: invalidation.newEnd, invalidation });
            let progress = skeleton.stepIncrementalLayout(generation, 0, 1);
            for (let slice = 0; slice < 100_000 && !progress.complete; slice++) {
                progress = skeleton.stepIncrementalLayout(generation, 0, 1);
            }
            const fresh = skeletonOf(next);
            fresh.calculate();
            expect(normalize(skeleton.getSkeletonData()!.pages)).toEqual(normalize(fresh.getSkeletonData()!.pages));
            skeleton.dispose();
            fresh.dispose();
        });
    }

    it('keeps one layout of the document while the Worker lays an edit out', () => {
        // The layout Worker (shared publications) lets the pages of the layout before go once the new layout has gone
        // past them: their placeholders keep only their size and offsets. The pages ahead stay for the meeting with the
        // layout before.
        const snapshot = withText(document(1, () => 1), 400);
        const skeleton = skeletonOf(snapshot);
        skeleton.calculate();
        const previous = skeleton.getSkeletonData()!;
        const pages = [...previous.pages];
        const { next, invalidation, offset } = addLines(snapshot, 'line 40 of', 4);
        skeleton.getViewModel().reset(new DocumentDataModel(structuredClone(next)));
        const generation = skeleton.startIncrementalLayout({ reason: 'edit', anchor: offset, priorityAnchor: invalidation.newEnd, invalidation });
        let progress = skeleton.stepIncrementalLayout(generation, 0, 1);
        let released = 0;
        for (let slice = 0; slice < 100_000 && !progress.complete; slice++) {
            progress = skeleton.stepIncrementalLayout(generation, 0, 1);
            released = Math.max(released, previous.pages.filter((page, index) => page !== pages[index] && page.isLayoutPlaceholder && page.sections.length === 0).length);
        }
        expect(released).toBeGreaterThan(0);
        const fresh = skeletonOf(next);
        fresh.calculate();
        expect(normalize(skeleton.getSkeletonData()!.pages)).toEqual(normalize(fresh.getSkeletonData()!.pages));
        expect(skeleton.getLayoutMap()).toEqual(fresh.getLayoutMap());
        skeleton.dispose();
        fresh.dispose();
    });

    it('lets the layout before and the pass before go when the Worker lays the whole document out again', () => {
        // A table of contents whose pages change: the layout of the edit lays the document out again for its fields.
        // From then on nothing of the layout before nor of the pass before stays: their pages are placeholders, and
        // the anchors of the drawings of the pass before, which hold the lines of its paragraphs, are gone.
        const { snapshot, dataStream } = tableOfContents(4, 300);
        const skeleton = skeletonOf(snapshot);
        skeleton.calculate();
        const offset = dataStream.indexOf('R3.0');
        const { next, invalidation } = addLines(snapshot, 'R3.0', 300);
        skeleton.getViewModel().reset(new DocumentDataModel(structuredClone(next)));
        const generation = skeleton.startIncrementalLayout({ reason: 'edit', anchor: offset, priorityAnchor: invalidation.newEnd, invalidation });
        let progress = skeleton.stepIncrementalLayout(generation, 0, 1);
        let checked = false;
        for (let slice = 0; slice < 100_000 && !progress.complete; slice++) {
            progress = skeleton.stepIncrementalLayout(generation, 0, 1);
            if (!checked && (progress.paginationRevision ?? 0) > 0) {
                checked = true;
                const shown = skeleton.getSkeletonData()!;
                expect(shown.pages.every((page) => page.isLayoutPlaceholder && page.sections.length === 0)).toBe(true);
                expect(shown.drawingAnchor?.size ?? 0).toBe(0);
            }
        }
        expect(checked).toBe(true);
        const fresh = skeletonOf(next);
        fresh.calculate();
        expect(normalize(skeleton.getSkeletonData()!.pages)).toEqual(normalize(fresh.getSkeletonData()!.pages));
        skeleton.dispose();
        fresh.dispose();
    });

    for (const [isolate, header] of [[false, null], [true, null], [false, 'PAGE'], [false, 'NUMPAGES'], [true, 'NUMPAGES']] as const) {
        it(`meets the pass before after the fields when it lays the document out again for them (isolated: ${isolate}, header: ${header})`, () => {
            // A table of contents whose pages change: the pass laid out again for its PAGEREF fields lays the body
            // out as the pass before did once it is past the last field, and meets it there as the layout of an edit
            // meets the layout before.
            // (the stories show the page and the page count of the pass: the pages it meets take its stories)
            const contents = tableOfContents(4, 300);
            const { dataStream } = contents;
            const snapshot = header == null ? contents.snapshot : withPageHeader(contents.snapshot, header);
            const skeleton = DocumentSkeleton.create(new DocumentViewModel(new DocumentDataModel(structuredClone(snapshot))), locale, { isolateIncrementalPublications: isolate });
            skeleton.calculate();
            const offset = dataStream.indexOf('R3.0');
            const { next, invalidation } = addLines(snapshot, 'R3.0', 300);
            skeleton.getViewModel().reset(new DocumentDataModel(structuredClone(next)));
            const generation = skeleton.startIncrementalLayout({ reason: 'edit', anchor: offset, priorityAnchor: invalidation.newEnd, invalidation });
            let progress = skeleton.stepIncrementalLayout(generation, 0, 1);
            let passSteps = -1;
            for (let slice = 0; slice < 100_000 && !progress.complete; slice++) {
                progress = skeleton.stepIncrementalLayout(generation, 0, 1);
                if (passSteps >= 0 || (progress.paginationRevision ?? 0) > 0) {
                    passSteps++;
                }
            }
            expect(progress.complete).toBe(true);
            // the pass lays out the pages of the table of contents and the next one, not the 1.500 blocks after them
            expect(passSteps).toBeGreaterThanOrEqual(0);
            expect(passSteps).toBeLessThan(50);
            const fresh = skeletonOf(next);
            fresh.calculate();
            expect(normalize(skeleton.getSkeletonData()!.pages)).toEqual(normalize(fresh.getSkeletonData()!.pages));
            const stories = (data: ReturnType<DocumentSkeleton['getSkeletonData']>) => normalize(data!.pages.map((page) =>
                data!.skeHeaders.get(page.headerId)?.get(page.headerLayoutKey ?? page.pageWidth)));
            expect(stories(skeleton.getSkeletonData())).toEqual(stories(fresh.getSkeletonData()));
            expect(skeleton.getLayoutMap()).toEqual(fresh.getLayoutMap());
            skeleton.dispose();
            fresh.dispose();
        });
    }

    /** Stop after the caret was published and the old layout started releasing pages, as a second key can. */
    function interruptAfterRelease(skeleton: DocumentSkeleton, { next, invalidation }: ReturnType<typeof insert>) {
        skeleton.getViewModel().reset(new DocumentDataModel(structuredClone(next)));
        const generation = skeleton.startIncrementalLayout({ reason: 'edit', anchor: invalidation.oldStart, priorityAnchor: invalidation.newEnd, invalidation });
        let published = false;
        for (let step = 0; step < 10_000 && skeleton.hasCompleteLayout(); step++) {
            const progress = skeleton.stepIncrementalLayout(generation, 0, 1);
            published ||= progress.didPublishAnchor === true;
            if (progress.complete) {
                break;
            }
        }
        expect(published).toBe(true);
        expect(skeleton.hasCompleteLayout()).toBe(false);
        expect(skeleton.getLayoutProgress()?.complete).toBe(false);
        skeleton.cancelIncrementalLayout(generation);
    }

    for (const [name, second] of [
        ['next to the first', 'r6l4'],
        ['in a row before it', 'r2l2'],
        ['in the text after the table', 'line 20 of'],
    ] as const) {
        it(`keeps lists in table cells when another edit interrupts pagination (${name})`, () => {
            const initial = withText(document(12, () => 15, 0, false, true), 400);
            const stream = initial.body!.dataStream;
            const breakAt = stream.indexOf(P, stream.indexOf('line 300 of'));
            const opening = initial.body!.paragraphs!.find((paragraph) => paragraph.startIndex === breakAt)!;
            opening.paragraphStyle = { ...opening.paragraphStyle, pageBreakBefore: BooleanNumber.TRUE };
            const skeleton = skeletonOf(initial);
            skeleton.calculate();
            // The added lines move the pages up to the forced break.
            const first = addLines(initial, 'r6l3', 2);
            for (const paragraph of first.next.body!.paragraphs!) {
                if (paragraph.startIndex >= first.offset && paragraph.startIndex < first.invalidation.newEnd) {
                    paragraph.bullet = { listType: PresetListType.ORDER_LIST, listId: 'cells', nestingLevel: 0 };
                }
            }
            interruptAfterRelease(skeleton, first);
            const { next, invalidation } = insert(first.next, first.next.body!.dataStream.indexOf(second), 'xyz ');
            edit(skeleton, next, invalidation);
            const fresh = skeletonOf(next);
            fresh.calculate();
            expect(normalize(skeleton.getSkeletonData()!.pages)).toEqual(normalize(fresh.getSkeletonData()!.pages));
            expect(skeleton.getLayoutMap()).toEqual(fresh.getLayoutMap());
            skeleton.dispose();
            fresh.dispose();
        });
    }

    for (const second of [82, 36, 118]) {
        it(`keeps numbered paragraphs when a key cancels the layout and resumes at line ${second}`, () => {
            // The first edit starts partway through a numbered list. Its publication only knows the last
            // counter before that page. Rewinding from it to an earlier page used to restart the list at 1.
            const initial = withText(document(1, () => 1), 165);
            for (const paragraph of initial.body!.paragraphs!.slice(3)) {
                paragraph.bullet = { listType: PresetListType.ORDER_LIST, listId: 'lines', nestingLevel: 0 };
            }
            const skeleton = skeletonOf(initial);
            skeleton.calculate();
            const first = addLines(initial, 'line 80 of', 2);
            interruptAfterRelease(skeleton, first);
            const { next, invalidation } = insert(first.next, first.next.body!.dataStream.indexOf(`line ${second} of`), 'x');
            const changed = edit(skeleton, next, invalidation);
            const fresh = skeletonOf(next);
            fresh.calculate();
            expect(changed).toBeLessThan(fresh.getSkeletonData()!.pages.length);
            expect(normalize(skeleton.getSkeletonData()!.pages)).toEqual(normalize(fresh.getSkeletonData()!.pages));
            expect(skeleton.getLayoutMap()).toEqual(fresh.getLayoutMap());
            skeleton.dispose();
            fresh.dispose();
        });
    }

    it('rebuilds in Worker slices after cancellation without a clean checkpoint', () => {
        const initial = withPageHeader(withText(document(1, () => 1), 100));
        // A numbered header excludes clean starts from the map.
        initial.headers!.header.body!.paragraphs![0].bullet = { listType: PresetListType.ORDER_LIST, listId: 'header', nestingLevel: 0 };
        const skeleton = skeletonOf(initial);
        skeleton.calculate();
        expect(skeleton.getLayoutMap()!.pages.every((page) => page.start == null)).toBe(true);
        const first = addLines(initial, 'line 22 of', 2);
        skeleton.getViewModel().reset(new DocumentDataModel(structuredClone(first.next)));
        const generation = skeleton.startIncrementalLayout({ reason: 'edit', anchor: first.offset, priorityAnchor: first.invalidation.newEnd, invalidation: first.invalidation });
        expect(skeleton.stepIncrementalLayout(generation, 0, 1).complete).toBe(false);
        const { next, invalidation } = insert(first.next, first.next.body!.dataStream.indexOf('line 70 of'), 'x');
        const fresh = skeletonOf(next);
        fresh.calculate();
        expect(edit(skeleton, next, invalidation)).toBe(fresh.getSkeletonData()!.pages.length);
        expect(normalize(skeleton.getSkeletonData()!.pages)).toEqual(normalize(fresh.getSkeletonData()!.pages));
        expect(skeleton.getLayoutMap()).toEqual(fresh.getLayoutMap());
        skeleton.dispose();
        fresh.dispose();
    });

    it.each([false, true])('keeps disjoint edits across Worker cancellations (after release: %s)', (afterRelease) => {
        let snapshot = withText(document(1, () => 1), 180);
        const session = new DocumentLayoutSession(new DocumentDataModel(structuredClone(snapshot)), locale);
        const published = new Map<number, ReturnType<typeof DocumentLayoutSession.hydratePage>>();
        const stepOnce = (generation: number) => {
            const { progress, publication } = session.step(generation, 0, 1);
            if (publication?.kind === 'page') {
                for (const patch of publication.pages) {
                    published.set(patch.pageIndex, DocumentLayoutSession.hydratePage(patch, snapshot));
                }
            }
            return progress;
        };
        const finish = (generation: number) => {
            for (let step = 0; step < 1000; step++) {
                if (stepOnce(generation).complete) {
                    return;
                }
            }
            throw new Error('Layout did not complete');
        };
        finish(session.start({ reason: 'initial' }));
        const start = (change: ReturnType<typeof insert>) => {
            const { next, invalidation } = change;
            snapshot = next;
            session.resetDataModel(new DocumentDataModel(structuredClone(next)));
            return session.start({ reason: 'edit', anchor: invalidation.oldStart, priorityAnchor: invalidation.newEnd, invalidation });
        };
        if (afterRelease) {
            const first = start(addLines(snapshot, 'line 70 of', 2));
            let progress = stepOnce(first);
            for (let step = 0; step < 1000 && !progress.didPublishAnchor; step++) {
                progress = stepOnce(first);
            }
            expect(progress.didPublishAnchor).toBe(true);
            // Let the layout pass the next page, then interrupt it. The next edit itself gets only a single slice.
            const count = progress.publishedPageCount;
            for (let step = 0; step < 1000 && progress.publishedPageCount === count; step++) {
                progress = stepOnce(first);
            }
            expect(progress.complete).toBe(false);
            expect(progress.publishedPageCount).toBeGreaterThan(count);
        }
        const second = start(insert(snapshot, snapshot.body!.dataStream.indexOf('line 35 of'), 'before '));
        expect(stepOnce(second).didPublish).toBe(false);
        const third = start(insert(snapshot, snapshot.body!.dataStream.indexOf('line 140 of'), 'after '));
        expect(stepOnce(second).cancelled).toBe(true);
        expect(session.getLayoutMap()).toBeNull();
        finish(third);
        const fresh = skeletonOf(snapshot);
        fresh.calculate();
        expect(session.getLayoutMap()).toEqual(fresh.getLayoutMap());
        for (const [index, page] of fresh.getSkeletonData()!.pages.entries()) {
            const received = DocumentLayoutSession.hydratePage(session.getPage(index)!, snapshot);
            expect(normalize(received)).toEqual(normalize(page));
            expect(normalize(published.get(index)), `published page ${index}`).toEqual(normalize(page));
        }
        session.dispose();
        fresh.dispose();
    });

    it('ends as calculate() after edits one after the other, each started before the last one ended', () => {
        const snapshot = document(60, () => 1);
        let current = snapshot;
        const skeleton = skeletonOf(current);
        skeleton.calculate();
        for (const marker of ['r10l0', 'r40l0', 'After']) {
            const { next, invalidation } = insert(current, current.body!.dataStream.indexOf(marker), 'more words ');
            skeleton.getViewModel().reset(new DocumentDataModel(structuredClone(next)));
            const generation = skeleton.startIncrementalLayout({ reason: 'edit', anchor: invalidation.oldStart, priorityAnchor: invalidation.newEnd, invalidation });
            // a few slices only: the next edit comes before the layout ends
            for (let slice = 0; slice < 3; slice++) {
                skeleton.stepIncrementalLayout(generation, 0, 1);
            }
            current = next;
        }
        skeleton.makeDirty(true);
        const generation = skeleton.startIncrementalLayout({ reason: 'edit' });
        let progress = skeleton.stepIncrementalLayout(generation, 0, 1);
        for (let slice = 0; slice < 10_000 && !progress.complete; slice++) {
            progress = skeleton.stepIncrementalLayout(generation, 0, 1);
        }
        const fresh = skeletonOf(current);
        fresh.calculate();
        expect(normalize(skeleton.getSkeletonData()!.pages)).toEqual(normalize(fresh.getSkeletonData()!.pages));
        expect(skeleton.getLayoutMap()).toEqual(fresh.getLayoutMap());
        skeleton.dispose();
        fresh.dispose();
    });
});
