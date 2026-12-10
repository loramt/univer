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

import type { IDocumentData, IParagraph } from '@univerjs/core';
import { BooleanNumber, CustomRangeType, DataStreamTreeTokenType, DocumentDataModel, DocumentFlavor, LocaleService, LocaleType, PresetListType, SpacingRule, Univer } from '@univerjs/core';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { IDocumentLayoutMap } from '../layout-map';
import { DocumentLayoutSession } from '../../../../worker-layout';
import { DocumentViewModel } from '../../view-model/document-view-model';
import { DocumentSkeleton } from '../doc-skeleton';
import { FontCache } from '../shaping-engine/font-cache';

const T = DataStreamTreeTokenType;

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

/**
 * A document of numbered paragraphs, some of them headings after a page break, a table of contents whose PAGEREF
 * fields point to them, and a header with the page number: its pages start cleanly at the headings.
 */
function document(): IDocumentData {
    let dataStream = '';
    const paragraphs: IParagraph[] = [];
    const customRanges: NonNullable<IDocumentData['body']>['customRanges'] = [];
    const paragraph = (text: string, style: Partial<IParagraph> = {}) => {
        dataStream += text;
        paragraphs.push({ paragraphId: `p${paragraphs.length}`, startIndex: dataStream.length, paragraphStyle: { lineSpacing: 20, spacingRule: SpacingRule.EXACT }, ...style });
        dataStream += T.PARAGRAPH;
    };
    for (let n = 1; n <= 4; n++) {
        const before = `Chapter ${n} `;
        const start = dataStream.length + before.length;
        customRanges.push({ rangeId: `field-${n}`, rangeType: CustomRangeType.FIELD, startIndex: start, endIndex: start + 2, properties: { fieldType: 'PAGEREF', instruction: `PAGEREF _Toc${n} \\h` } });
        paragraph(`${before}${T.CUSTOM_RANGE_START}9${T.CUSTOM_RANGE_END}`);
    }
    for (let n = 1; n <= 4; n++) {
        customRanges.push({ rangeId: `bookmark-${n}`, rangeType: CustomRangeType.BOOKMARK, startIndex: dataStream.length, endIndex: dataStream.length, properties: { name: `_Toc${n}` } });
        paragraph(`Title ${n}`, { paragraphStyle: { lineSpacing: 20, spacingRule: SpacingRule.EXACT, pageBreakBefore: BooleanNumber.TRUE } });
        for (let k = 0; k < 9; k++) {
            paragraph(`item ${n}.${k} of a numbered list${k === 4 ? `, broken${T.PAGE_BREAK}here,` : ''} that goes on`, {
                bullet: { listType: PresetListType.ORDER_LIST, listId: 'numbers', nestingLevel: k % 2 },
            });
        }
    }
    dataStream += T.SECTION_BREAK;
    const header = `${T.CUSTOM_RANGE_START}1${T.CUSTOM_RANGE_END}${T.PARAGRAPH}${T.SECTION_BREAK}`;
    return {
        id: 'layout-map',
        body: { dataStream, paragraphs, customRanges, sectionBreaks: [{ sectionId: 'body', startIndex: dataStream.length - 1 }] },
        headers: {
            header: {
                headerId: 'header',
                body: {
                    dataStream: header,
                    paragraphs: [{ paragraphId: 'h', startIndex: 3 }],
                    sectionBreaks: [{ sectionId: 'h', startIndex: 4 }],
                    customRanges: [{ rangeId: 'page', rangeType: CustomRangeType.FIELD, startIndex: 0, endIndex: 2, properties: { fieldType: 'PAGE' } }],
                },
            },
        },
        documentStyle: {
            documentFlavor: DocumentFlavor.TRADITIONAL,
            pageSize: { width: 240, height: 110 },
            marginTop: 30,
            marginBottom: 20,
            marginLeft: 20,
            marginRight: 20,
            marginHeader: 5,
            defaultHeaderId: 'header',
            textStyle: { ff: 'Arial', fs: 11 },
        },
    };
}

describe('layout map', () => {
    let univer: Univer;
    let locale: LocaleService;
    beforeEach(() => {
        Reflect.set(FontCache, '_context', null);
        FontCache.invalidateMetrics(() => true);
        vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
            font: '',
            measureText(this: CanvasRenderingContext2D, value: string) {
                return { width: value.length * 5, fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2, actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2 };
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

    function fromMap(snapshot: IDocumentData, map: IDocumentLayoutMap, pageIndex: number) {
        const skeleton = skeletonOf(snapshot);
        const generation = skeleton.startLayoutFromMap(map, pageIndex);
        expect(generation).not.toBeNull();
        let progress;
        for (let slice = 0; slice < 10_000; slice++) {
            progress = skeleton.stepLayoutFromMap(generation!, 0);
            if (progress.done) {
                break;
            }
        }
        return { skeleton, progress: progress! };
    }

    it('lays out every page from the map as calculate() lays it out', () => {
        const snapshot = document();
        const whole = skeletonOf(snapshot);
        whole.calculate();
        const map = JSON.parse(JSON.stringify(whole.getLayoutMap())) as IDocumentLayoutMap;
        const pages = whole.getSkeletonData()!.pages;
        expect(map.pageCount).toBe(pages.length);
        expect(map.pageCount).toBeGreaterThan(8);
        // the headings start their pages cleanly, the pages that continue a list item or the list do not all
        const starts = map.pages.flatMap((page, index) => (page.start ? [index] : []));
        expect(starts.length).toBeGreaterThan(3);
        expect(starts.length).toBeLessThan(map.pageCount);
        for (let index = 0; index < map.pageCount; index++) {
            const { skeleton, progress } = fromMap(snapshot, map, index);
            expect(progress.mismatch).toBeNull();
            expect(progress.lastPageIndex).toBeGreaterThanOrEqual(index);
            const data = skeleton.getSkeletonData()!;
            // the extent of the document is right: every page, laid out or a placeholder of the map's size
            expect(data.pages.length).toBe(map.pageCount);
            data.pages.forEach((page, pageIndex) => {
                expect([page.pageWidth, page.pageHeight, page.marginTop]).toEqual([pages[pageIndex].pageWidth, pages[pageIndex].pageHeight, pages[pageIndex].marginTop]);
            });
            for (let laid = progress.firstPageIndex; laid <= progress.lastPageIndex; laid++) {
                expect(normalize(data.pages[laid])).toEqual(normalize(pages[laid]));
                const key = data.pages[laid].headerLayoutKey;
                expect(key).toBe(pages[laid].headerLayoutKey);
                expect(normalize(data.skeHeaders.get('header')?.get(key!))).toEqual(normalize(whole.getSkeletonData()!.skeHeaders.get('header')?.get(key!)));
            }
            skeleton.dispose();
        }
        whole.dispose();
    });

    it('gives the same map after the incremental layout', () => {
        const snapshot = document();
        const whole = skeletonOf(snapshot);
        whole.calculate();
        const steps = skeletonOf(snapshot);
        const generation = steps.startIncrementalLayout({ reason: 'initial' });
        for (let slice = 0; slice < 10_000 && !steps.stepIncrementalLayout(generation, 0, 1).complete; slice++) {
            // one block a slice
        }
        expect(steps.getLayoutMap()).toEqual(whole.getLayoutMap());
        whole.dispose();
        steps.dispose();
    });

    it('shows every page of the map, at its size, from the first page laid out, and the layout itself at the end', () => {
        const snapshot = document();
        const whole = skeletonOf(snapshot);
        whole.calculate();
        const map = JSON.parse(JSON.stringify(whole.getLayoutMap())) as IDocumentLayoutMap;
        const pages = whole.getSkeletonData()!.pages;
        const steps = skeletonOf(snapshot);
        steps.setLayoutMapExtent(map);
        const generation = steps.startIncrementalLayout({ reason: 'initial' });
        let progress = steps.stepIncrementalLayout(generation, 0, 1);
        for (let slice = 0; slice < 10_000 && !progress.didPublish; slice++) {
            progress = steps.stepIncrementalLayout(generation, 0, 1);
        }
        const first = steps.getSkeletonData()!.pages;
        expect(first.length).toBe(map.pageCount);
        expect(progress.estimatedPageCount).toBe(map.pageCount);
        const laid = first.findIndex((page) => page.isLayoutPlaceholder);
        expect(laid).toBeGreaterThan(0);
        first.forEach((page, index) => {
            expect([page.pageWidth, page.pageHeight, page.marginTop, page.marginBottom]).toEqual([pages[index].pageWidth, pages[index].pageHeight, pages[index].marginTop, pages[index].marginBottom]);
            if (index >= laid) {
                expect([page.st, page.ed, page.pageNumber]).toEqual([pages[index].st, pages[index].ed, pages[index].pageNumber]);
            }
        });
        for (let slice = 0; slice < 10_000 && !progress.complete; slice++) {
            progress = steps.stepIncrementalLayout(generation, 0, 1);
        }
        const last = steps.getSkeletonData()!.pages;
        expect(last.some((page) => page.isLayoutPlaceholder)).toBe(false);
        expect(last.map((page) => normalize(page))).toEqual(pages.map((page) => normalize(page)));
        // without a map, the estimate
        steps.setLayoutMapExtent(null);
        whole.dispose();
        steps.dispose();
    });

    it('gives the same map after the incremental layout without page fields in the stories', () => {
        // The PAGEREF fields of the body take their pages in place in calculate(); the incremental layout measured them
        // on pages without the offsets of the document, did not find them and laid the document out again.
        const snapshot = document();
        delete snapshot.headers;
        delete snapshot.documentStyle.defaultHeaderId;
        const whole = skeletonOf(snapshot);
        whole.calculate();
        const steps = skeletonOf(snapshot);
        const generation = steps.startIncrementalLayout({ reason: 'initial' });
        for (let slice = 0; slice < 10_000 && !steps.stepIncrementalLayout(generation, 0, 1).complete; slice++) {
            // one block a slice
        }
        expect(whole.getLayoutMap()!.fields.references?.length).toBeGreaterThan(0);
        expect(steps.getLayoutMap()).toEqual(whole.getLayoutMap());
        whole.dispose();
        steps.dispose();
    });

    it('tells the caller when a page does not end where the map says', () => {
        const snapshot = document();
        const whole = skeletonOf(snapshot);
        whole.calculate();
        const map = JSON.parse(JSON.stringify(whole.getLayoutMap())) as IDocumentLayoutMap;
        const start = map.pages.findIndex((page, index) => index > 0 && page.start != null);
        map.pages[start].ed -= 1;
        const { progress } = fromMap(snapshot, map, start);
        expect(progress.done).toBe(true);
        expect(progress.mismatch).toMatch(/^page /);
        whole.dispose();
    });

    it('crosses the boundary of a Worker: the map and the publications are plain data', () => {
        const snapshot = document();
        const session = new DocumentLayoutSession(new DocumentDataModel(structuredClone(snapshot)), locale);
        const generation = session.start({ reason: 'initial' });
        for (let slice = 0; slice < 10_000 && !session.step(generation, 0, 1).progress.complete; slice++) {
            // the whole layout
        }
        const map = structuredClone(session.getLayoutMap())!;
        const other = new DocumentLayoutSession(new DocumentDataModel(structuredClone(snapshot)), locale);
        const target = map.pageCount - 1;
        const mapGeneration = other.startFromLayoutMap(map, target)!;
        const first = other.stepFromLayoutMap(mapGeneration, 0);
        // the first slice publishes every page of the map, placeholders of their size
        expect(first.publication?.kind === 'page' && first.publication.pages.length).toBe(map.pageCount);
        let result = first;
        while (!result.progress.done) {
            result = other.stepFromLayoutMap(mapGeneration, 0);
        }
        expect(result.progress.mismatch).toBeNull();
        expect(structuredClone(result.publication)).toEqual(result.publication);
        session.dispose();
        other.dispose();
    });
});
