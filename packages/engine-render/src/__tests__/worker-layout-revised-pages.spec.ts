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

import type { ICustomRange, IDocumentData, IParagraph } from '@univerjs/core';
import { CustomRangeType, DashStyleType, DataStreamTreeTokenType, DocumentDataModel, DocumentFlavor, LocaleService, LocaleType, SpacingRule, Univer } from '@univerjs/core';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { DocumentSkeleton } from '../components/docs/layout/doc-skeleton';
import { FontCache } from '../components/docs/layout/shaping-engine/font-cache';
import { DocumentViewModel } from '../components/docs/view-model/document-view-model';
import { DocumentLayoutSession } from '../worker-layout';

// The borders of a group that goes on to a later page can change when the layout ends (the Mosaico of Golden Group,
// page 73): here only the final pass over every page sets them, so every page sent before it changes.
const borders = vi.hoisted(() => ({ partial: true }));
vi.mock('../components/docs/layout/tools', async (importOriginal) => {
    const actual = await importOriginal<typeof import('../components/docs/layout/tools')>();
    return {
        ...actual,
        updateParagraphBorders: (...args: Parameters<typeof actual.updateParagraphBorders>) => {
            const [, pages, targetPages] = args;
            if (borders.partial || targetPages == null || targetPages === pages) {
                actual.updateParagraphBorders(...args);
            }
        },
    };
});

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

/** Paragraphs with borders, of `lines` lines each, on pages of three lines: the groups of borders go across pages. */
function borderedParagraphs(count: number, words: number): IDocumentData {
    let dataStream = '';
    const border = { color: { rgb: '#555555' }, width: 2, padding: 1, dashStyle: DashStyleType.SOLID };
    const paragraphs: IParagraph[] = Array.from({ length: count }, (_, index) => {
        dataStream += `${'word '.repeat(words)}${index}${DataStreamTreeTokenType.PARAGRAPH}`;
        return {
            startIndex: dataStream.length - 1,
            paragraphId: `p${index}`,
            paragraphStyle: { lineSpacing: 20, spacingRule: SpacingRule.EXACT, borderTop: border, borderBottom: border, borderBetween: border },
        };
    });
    dataStream += DataStreamTreeTokenType.SECTION_BREAK;
    return {
        id: 'worker-borders',
        body: { dataStream, paragraphs, sectionBreaks: [{ sectionId: 'body', startIndex: dataStream.length - 1 }] },
        documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, pageSize: { width: 180, height: 100 }, marginTop: 10, marginBottom: 10, marginLeft: 10, marginRight: 10 },
    };
}

describe('pages the layout Worker sent before the layout ended', () => {
    afterEach(() => vi.restoreAllMocks());

    it('are sent again when the final borders change them, and Main ends with the pages of calculate()', () => {
        Reflect.set(FontCache, '_context', null);
        FontCache.invalidateMetrics(() => true);
        vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
            font: '',
            measureText(this: CanvasRenderingContext2D, value: string) {
                return { width: value.length * 5, fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2, actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2 };
            },
        } as unknown as CanvasRenderingContext2D);
        const univer = new Univer();
        const locale = univer.__getInjector().get(LocaleService);
        locale.setLocale(LocaleType.EN_US);
        borders.partial = false;
        for (const words of [1, 3, 5, 8]) {
            const snapshot = borderedParagraphs(12, words);
            const expected = DocumentSkeleton.create(new DocumentViewModel(new DocumentDataModel(structuredClone(snapshot))), locale);
            const target = DocumentSkeleton.create(new DocumentViewModel(new DocumentDataModel(structuredClone(snapshot))), locale);
            const session = new DocumentLayoutSession(new DocumentDataModel(structuredClone(snapshot)), locale);
            try {
                expected.calculate();
                target.beginExternalLayout({ reason: 'initial' });
                const generation = session.start({ reason: 'initial', priorityAnchor: 0 });
                let complete = false;
                for (let step = 0; step < 1000 && !complete; step++) {
                    const result = session.step(generation, 0, 1);
                    if (result.publication) {
                        target.applyLayoutPublication(structuredClone(result.publication), result.progress);
                    }
                    complete = result.progress.complete;
                }
                expect(complete).toBe(true);
                expect(normalize(target.getSkeletonData()!.pages)).toEqual(normalize(expected.getSkeletonData()!.pages));
            } finally {
                session.dispose();
                target.dispose();
                expected.dispose();
            }
        }
        borders.partial = true;
        univer.dispose();
    });

    it('are sent again when the fields of the body take their pages at the end of the layout', () => {
        // A table of contents whose PAGEREF fields show the saved "9" until the layout knows the pages of their
        // headings, and then show them in place: the pages of the table of contents were sent before (probes
        // sonda-collegamenti-indice and verifica26-p26-collegamenti of the bench).
        Reflect.set(FontCache, '_context', null);
        FontCache.invalidateMetrics(() => true);
        vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
            font: '',
            measureText(this: CanvasRenderingContext2D, value: string) {
                return { width: value.length * 5, fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2, actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2 };
            },
        } as unknown as CanvasRenderingContext2D);
        const P = DataStreamTreeTokenType.PARAGRAPH;
        let dataStream = '';
        const customRanges: ICustomRange[] = [];
        for (let n = 1; n <= 6; n++) {
            dataStream += `Chapter ${n} `;
            const start = dataStream.length;
            dataStream += `${DataStreamTreeTokenType.CUSTOM_RANGE_START}9${DataStreamTreeTokenType.CUSTOM_RANGE_END}`;
            customRanges.push({ rangeId: `field-${n}`, rangeType: CustomRangeType.FIELD, startIndex: start, endIndex: dataStream.length - 1, properties: { fieldType: 'PAGEREF', instruction: `PAGEREF _Toc${n} \\h` } });
            dataStream += P;
        }
        for (let n = 1; n <= 6; n++) {
            dataStream += Array.from({ length: 2 }, (_, k) => `R${n}.${k}${P}`).join('');
            customRanges.push({ rangeId: `bookmark-${n}`, rangeType: CustomRangeType.BOOKMARK, startIndex: dataStream.length, endIndex: dataStream.length, properties: { name: `_Toc${n}` } });
            dataStream += `Title ${n}${P}`;
        }
        dataStream += DataStreamTreeTokenType.SECTION_BREAK;
        const snapshot: IDocumentData = {
            id: 'worker-table-of-contents',
            body: {
                dataStream,
                paragraphs: [...dataStream.matchAll(/\r/g)].map((match, index) => ({ paragraphId: `p-${index}`, startIndex: match.index!, paragraphStyle: { lineSpacing: 20, spacingRule: SpacingRule.EXACT } })),
                sectionBreaks: [{ startIndex: dataStream.length - 1, sectionId: 'body' }],
                customRanges,
            },
            documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, pageSize: { width: 180, height: 100 }, marginTop: 10, marginBottom: 10, marginLeft: 10, marginRight: 10 },
        };
        const univer = new Univer();
        const locale = univer.__getInjector().get(LocaleService);
        locale.setLocale(LocaleType.EN_US);
        const expected = DocumentSkeleton.create(new DocumentViewModel(new DocumentDataModel(structuredClone(snapshot))), locale);
        const target = DocumentSkeleton.create(new DocumentViewModel(new DocumentDataModel(structuredClone(snapshot))), locale);
        const session = new DocumentLayoutSession(new DocumentDataModel(structuredClone(snapshot)), locale);
        try {
            expected.calculate();
            expect(expected.getSkeletonData()!.pages.length).toBeGreaterThan(3);
            target.beginExternalLayout({ reason: 'initial' });
            const generation = session.start({ reason: 'initial', priorityAnchor: 0 });
            let complete = false;
            for (let step = 0; step < 1000 && !complete; step++) {
                const result = session.step(generation, 0, 1);
                if (result.publication) {
                    target.applyLayoutPublication(structuredClone(result.publication), result.progress);
                }
                complete = result.progress.complete;
            }
            expect(complete).toBe(true);
            expect(normalize(target.getSkeletonData()!.pages)).toEqual(normalize(expected.getSkeletonData()!.pages));
        } finally {
            session.dispose();
            target.dispose();
            expected.dispose();
            univer.dispose();
        }
    });
});
