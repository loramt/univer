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
import { createDocumentModelWithStyle, DataStreamTreeTokenType, DocumentFlavor, LocaleType } from '@univerjs/core';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { IDocLayoutStartRequest } from '../../services/doc-layout-executor.service';
import { DocLayoutSessionStatus } from '../../services/doc-layout-executor.service';
import { DocsLayoutWorkerRuntime } from '../worker';

const UNIT_ID = 'layout-map';

function snapshot(): IDocumentData {
    // six pages, each opened by an explicit page break
    const pages = Array.from({ length: 6 }, (_, index) => `Page ${index} of the map${DataStreamTreeTokenType.PAGE_BREAK}\r`);
    const model = createDocumentModelWithStyle(pages.join(''), {});
    model.updateDocumentStyle({ documentFlavor: DocumentFlavor.TRADITIONAL });
    model.updateDocumentDataPageSize(240, 180);
    const data = structuredClone(model.getSnapshot());
    model.dispose();
    return { ...data, id: UNIT_ID };
}

function start(overrides: Partial<IDocLayoutStartRequest> = {}): IDocLayoutStartRequest {
    return {
        unitId: UNIT_ID,
        mountId: 'main',
        mountEpoch: 1,
        viewportEpoch: 1,
        metricsRevision: 1,
        baseRevision: 0,
        modelRevision: 0,
        mutations: [],
        reason: 'initial',
        budgetMs: 10_000,
        ...overrides,
    };
}

describe('a document opened from the map of its pages in the layout Worker', () => {
    beforeEach(() => {
        // a Worker: no DOM, a canvas that measures
        vi.stubGlobal('document', undefined);
        vi.stubGlobal('OffscreenCanvas', class {
            getContext() {
                return {
                    font: '',
                    textBaseline: 'alphabetic',
                    measureText(content: string) {
                        return {
                            width: content.length * 7,
                            fontBoundingBoxAscent: 9,
                            fontBoundingBoxDescent: 3,
                            actualBoundingBoxAscent: 8,
                            actualBoundingBoxDescent: 2,
                        };
                    },
                };
            }
        });
    });

    afterEach(() => {
        vi.unstubAllGlobals();
    });

    async function laidOut(runtime: DocsLayoutWorkerRuntime, mountEpoch: number) {
        const started = await runtime.startLayout(start({ mountEpoch }));
        expect(started.status).toBe(DocLayoutSessionStatus.ACCEPTED);
        let step = started.status === DocLayoutSessionStatus.ACCEPTED ? started.step : null;
        for (let slice = 0; slice < 1_000 && step != null && !step.progress.complete; slice++) {
            step = await runtime.stepLayout({ unitId: UNIT_ID, mountId: 'main', mountEpoch, viewportEpoch: 1, generation: step.progress.generation, budgetMs: 10_000 });
        }
        expect(step?.progress.complete).toBe(true);
    }

    it('publishes every page at its size, lays the pages out from the map, and gives the map of its complete layout', async () => {
        const runtime = new DocsLayoutWorkerRuntime();
        await runtime.createSession({ unitId: UNIT_ID, sessionEpoch: 1, snapshot: snapshot(), modelRevision: 0, locale: LocaleType.EN_US, direction: 'ltr' });
        await laidOut(runtime, 1);
        const map = await runtime.getLayoutMap({ unitId: UNIT_ID, mountId: 'main', mountEpoch: 1, viewportEpoch: 1, modelRevision: 0 });
        expect(map?.pageCount).toBeGreaterThan(3);
        // a map of another model revision is none
        expect(await runtime.getLayoutMap({ unitId: UNIT_ID, mountId: 'main', mountEpoch: 1, viewportEpoch: 1, modelRevision: 1 })).toBeNull();
        const complete = (await runtime.getLayoutPage({ unitId: UNIT_ID, mountId: 'main', mountEpoch: 1, viewportEpoch: 1, pageIndex: map!.pageCount - 1 })).page;

        const opened = await runtime.startLayout(start({ mountEpoch: 2, layoutMap: map!, layoutMapPageIndex: 0 }));
        expect(opened.status).toBe(DocLayoutSessionStatus.ACCEPTED);
        const step = opened.status === DocLayoutSessionStatus.ACCEPTED ? opened.step : null;
        expect(step?.layoutMap).toEqual({ used: true, mismatch: null });
        expect(step?.progress.publishedPageCount).toBe(map!.pageCount);
        expect(step?.publication?.kind === 'page' && step.publication.pages.length).toBe(map!.pageCount);
        // the last page, before the layout of the document reaches it, comes from the map
        const last = await runtime.getLayoutPage({ unitId: UNIT_ID, mountId: 'main', mountEpoch: 2, viewportEpoch: 1, pageIndex: map!.pageCount - 1 });
        expect(last.page?.page.st).toBe(complete?.page.st);
        expect(last.page?.page.ed).toBe(complete?.page.ed);
        expect(last.page?.page.sections.length).toBeGreaterThan(0);
        runtime.dispose();
    });

    it('drops a map the layout disagrees with and lays the document out from its first page', async () => {
        const runtime = new DocsLayoutWorkerRuntime();
        await runtime.createSession({ unitId: UNIT_ID, sessionEpoch: 1, snapshot: snapshot(), modelRevision: 0, locale: LocaleType.EN_US, direction: 'ltr' });
        await laidOut(runtime, 1);
        const map = (await runtime.getLayoutMap({ unitId: UNIT_ID, mountId: 'main', mountEpoch: 1, viewportEpoch: 1, modelRevision: 0 }))!;
        const wrong = { ...map, pages: map.pages.map((page) => ({ ...page, ed: page.ed + 1 })) };
        const opened = await runtime.startLayout(start({ mountEpoch: 2, layoutMap: wrong, layoutMapPageIndex: 0 }));
        const step = opened.status === DocLayoutSessionStatus.ACCEPTED ? opened.step : null;
        expect(step?.layoutMap?.used).toBe(false);
        expect(step?.layoutMap?.mismatch).toBeTruthy();
        expect(step?.progress.publishedPageCount).toBeLessThan(map.pageCount);
        runtime.dispose();
    });
});
