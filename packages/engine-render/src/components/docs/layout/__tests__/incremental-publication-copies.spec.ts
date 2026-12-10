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

import type { IDocumentData } from '@univerjs/core';
import { BooleanNumber, DataStreamTreeTokenType, DocumentDataModel, DocumentFlavor, LocaleService, LocaleType, Univer } from '@univerjs/core';
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { IDocumentSkeletonPage } from '../../../../basics/i-document-skeleton-cached';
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

/** `count` pages of two paragraphs each, the second of a page after a page break. */
function document(count: number): IDocumentData {
    let dataStream = '';
    const paragraphs = [];
    for (let index = 0; index < count * 2; index++) {
        dataStream += `paragraph ${index}`;
        paragraphs.push({
            paragraphId: `p${index}`,
            startIndex: dataStream.length,
            ...(index > 0 && index % 2 === 0 ? { paragraphStyle: { pageBreakBefore: BooleanNumber.TRUE } } : {}),
        });
        dataStream += T.PARAGRAPH;
    }
    dataStream += T.SECTION_BREAK;
    return {
        id: 'publication-copies',
        body: { dataStream, paragraphs, sectionBreaks: [{ sectionId: 'body', startIndex: dataStream.length - 1 }] },
        documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, pageSize: { width: 300, height: 400 }, marginTop: 20, marginBottom: 20, marginLeft: 20, marginRight: 20, textStyle: { ff: 'Arial', fs: 11 } },
    };
}

describe('isolated publications of a first layout', () => {
    afterEach(() => vi.restoreAllMocks());

    it('publish again the copy of a page that did not change, never the page of the active layout', () => {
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
        const snapshot = document(12);
        const whole = DocumentSkeleton.create(new DocumentViewModel(new DocumentDataModel(structuredClone(snapshot))), locale);
        const steps = DocumentSkeleton.create(new DocumentViewModel(new DocumentDataModel(structuredClone(snapshot))), locale);
        try {
            whole.calculate();
            const generation = steps.startIncrementalLayout({ reason: 'initial', priorityAnchor: 0 });
            const published: IDocumentSkeletonPage[][] = [];
            let complete = false;
            for (let slice = 0; slice < 1000 && !complete; slice++) {
                const progress = steps.stepIncrementalLayout(generation, 0, 1);
                complete = progress.complete;
                if (progress.didPublish && !complete) {
                    const live = (steps as unknown as { _activeLayout: { ctx: { skeleton: { pages: IDocumentSkeletonPage[] } } } })._activeLayout.ctx.skeleton.pages;
                    const pages = [...steps.getSkeletonData()!.pages];
                    expect(pages.some((page) => live.includes(page))).toBe(false);
                    published.push(pages);
                }
            }
            expect(complete).toBe(true);
            expect(published.length).toBeGreaterThan(8);
            // The first page, published at the start, is the same copy in the later publications.
            const first = published.find((pages) => pages.length >= 3)![0];
            expect(published.at(-1)![0]).toBe(first);
            expect(normalize(steps.getSkeletonData()!.pages)).toEqual(normalize(whole.getSkeletonData()!.pages));
        } finally {
            steps.dispose();
            whole.dispose();
            univer.dispose();
        }
    });
});
