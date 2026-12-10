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
import { DocumentFlavor, LocaleType } from '@univerjs/core';
import { FontCache } from '@univerjs/engine-render';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { IDocLayoutCreateSessionRequest, IDocLayoutStartRequest } from '../../services/doc-layout-executor.service';
import type { IDocsLayoutHostFontSource } from '../config/config';
import { DocLayoutSessionStatus } from '../../services/doc-layout-executor.service';
import { DocsLayoutWorkerClientService } from '../index';
import { DocsLayoutWorkerRuntime } from '../worker';

const UNIT_ID = 'host-fonts';

function snapshot(): IDocumentData {
    return {
        id: UNIT_ID,
        body: { dataStream: 'Hello\r\n', paragraphs: [{ startIndex: 5, paragraphId: 'p1' }], sectionBreaks: [{ startIndex: 6, sectionId: 's1' }] },
        documentStyle: {
            documentFlavor: DocumentFlavor.TRADITIONAL,
            pageSize: { width: 595, height: 842 },
            marginTop: 50,
            marginBottom: 50,
            marginLeft: 50,
            marginRight: 50,
        },
    };
}

function sessionRequest(hostFontState?: unknown): IDocLayoutCreateSessionRequest {
    return {
        unitId: UNIT_ID,
        sessionEpoch: 1,
        snapshot: snapshot(),
        modelRevision: 0,
        locale: LocaleType.EN_US,
        direction: 'ltr',
        ...(hostFontState === undefined ? {} : { hostFontState }),
    };
}

function startRequest(hostFontState?: unknown): IDocLayoutStartRequest {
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
        budgetMs: 1000,
        ...(hostFontState === undefined ? {} : { hostFontState }),
    };
}

describe('host fonts of the document layout Worker', () => {
    beforeEach(() => {
        // The Worker requires OffscreenCanvas; the measure itself is the jsdom canvas stub.
        vi.stubGlobal('OffscreenCanvas', class {
            getContext() {
                return null;
            }
        });
    });

    afterEach(() => {
        vi.unstubAllGlobals();
        FontCache.setFontGlyphMetricsResolver(null);
        FontCache.invalidateMetrics(() => true);
    });

    it('installs the state a request carries before it measures, and forgets what was measured before', async () => {
        const order: string[] = [];
        const runtime = new DocsLayoutWorkerRuntime(undefined, {
            hostFonts: {
                apply: async (state) => {
                    await Promise.resolve();
                    order.push(`apply ${String(state)}`);
                },
            },
        });
        FontCache.setFontMeasureCache('11pt Face', 'A', {
            width: 7,
            fontBoundingBoxAscent: 8,
            fontBoundingBoxDescent: 2,
            actualBoundingBoxAscent: 7,
            actualBoundingBoxDescent: 1,
        });
        await runtime.createSession(sessionRequest('fonts-1'));
        expect(order).toEqual(['apply fonts-1']);
        expect(FontCache.getFontMeasureCache('11pt Face', 'A')).toBeUndefined();

        const start = await runtime.startLayout(startRequest());
        expect(start.status).toBe(DocLayoutSessionStatus.ACCEPTED);
        expect(order).toEqual(['apply fonts-1']);
        runtime.dispose();
    });

    it('lays a mount out again from the start when the fonts change under it', async () => {
        const runtime = new DocsLayoutWorkerRuntime(undefined, { hostFonts: { apply: () => undefined } });
        await runtime.createSession(sessionRequest('fonts-1'));
        const first = await runtime.startLayout(startRequest());
        expect(first.status).toBe(DocLayoutSessionStatus.ACCEPTED);
        const sessions = (runtime as unknown as { _sessions: Map<string, { layoutSessions: Map<string, { layoutSession: unknown }> }> })._sessions;
        const before = sessions.get(UNIT_ID)!.layoutSessions.get('main')!.layoutSession;

        await runtime.startLayout({ ...startRequest(), reason: 'edit', anchor: 0 });
        expect(sessions.get(UNIT_ID)!.layoutSessions.get('main')!.layoutSession).toBe(before);

        await runtime.startLayout({ ...startRequest('fonts-2'), reason: 'edit', anchor: 0 });
        expect(sessions.get(UNIT_ID)!.layoutSessions.get('main')!.layoutSession).not.toBe(before);
        runtime.dispose();
    });

    it('refuses a state it has no applier for: the Worker would measure with other fonts than the page', async () => {
        const runtime = new DocsLayoutWorkerRuntime();
        await expect(runtime.createSession(sessionRequest('fonts-1'))).rejects.toThrow('no host font applier');
        await expect(runtime.startLayout(startRequest('fonts-1'))).rejects.toThrow('no host font applier');
        runtime.dispose();
    });

    it('fails the request whose state cannot be applied and still applies the next one', async () => {
        const applied: unknown[] = [];
        const runtime = new DocsLayoutWorkerRuntime(undefined, {
            hostFonts: {
                apply: (state) => {
                    if (state === 'broken') {
                        throw new Error('broken fonts');
                    }
                    applied.push(state);
                },
            },
        });
        await expect(runtime.createSession(sessionRequest('broken'))).rejects.toThrow('broken fonts');
        await runtime.createSession(sessionRequest('fonts-2'));
        expect(applied).toEqual(['fonts-2']);
        runtime.dispose();
    });
});

describe('host fonts of the document layout Worker client', () => {
    /** A client whose Worker never answers: only what it sends is looked at. */
    function client(hostFonts?: IDocsLayoutHostFontSource) {
        const service = new DocsLayoutWorkerClientService(
            () => ({ postMessage: () => undefined, addEventListener: () => undefined, removeEventListener: () => undefined, terminate: () => undefined }) as unknown as Worker,
            60_000,
            [],
            hostFonts ?? null
        );
        service.initialize().catch(() => undefined);
        return service as unknown as {
            _withHostFonts: (request: object) => { hostFontState?: unknown };
            _replaceRuntime: () => Promise<void>;
            dispose: () => void;
        };
    }

    it('sends the state of the host fonts once per revision, and everything again to a new Worker', async () => {
        let revision = 1;
        const captures: number[] = [];
        const service = client({
            revision: () => revision,
            capture: (epoch) => {
                captures.push(epoch);
                return `fonts-${revision}@${epoch}`;
            },
        });
        // the client is starting its first Worker
        await Promise.resolve();
        const first = service._withHostFonts({}).hostFontState as string;
        const epoch = Number(first.split('@')[1]);
        expect(first).toBe(`fonts-1@${epoch}`);
        expect(service._withHostFonts({}).hostFontState).toBeUndefined();
        revision = 2;
        expect(service._withHostFonts({}).hostFontState).toBe(`fonts-2@${epoch}`);
        expect(service._withHostFonts({}).hostFontState).toBeUndefined();

        // A new Worker (recover) receives the current state again, under a new epoch.
        service._replaceRuntime().catch(() => undefined);
        await Promise.resolve();
        expect(service._withHostFonts({}).hostFontState).toBe(`fonts-2@${epoch + 1}`);
        expect(captures).toEqual([epoch, epoch, epoch + 1]);
        service.dispose();
    });

    it('names every Worker of the page by its own epoch, also those of an editor mounted after another one', async () => {
        const epochs: number[] = [];
        const source = { revision: () => 1, capture: (epoch: number) => {
            epochs.push(epoch);
            return epoch;
        } };
        // an editor, closed; then another one in the same page
        const firstEditor = client(source);
        await Promise.resolve();
        firstEditor._withHostFonts({});
        firstEditor.dispose();
        const secondEditor = client(source);
        await Promise.resolve();
        expect(secondEditor._withHostFonts({}).hostFontState).toBeDefined();
        expect(new Set(epochs).size).toBe(2);
        secondEditor.dispose();
    });

    it('sends nothing without a host font source', () => {
        const service = client();
        const request = { unitId: UNIT_ID };
        expect(service._withHostFonts(request)).toBe(request);
        service.dispose();
    });
});

describe('host fonts at the start of the document layout Worker', () => {
    afterEach(() => {
        FontCache.setFontGlyphMetricsResolver(null);
        FontCache.invalidateMetrics(() => true);
    });

    it('installs the host fonts before the capabilities are measured, so that the probe compares the same fonts', async () => {
        const order: string[] = [];
        const runtime = new DocsLayoutWorkerRuntime(undefined, {
            hostFonts: {
                apply: (state) => {
                    order.push(`apply ${String(state)}`);
                },
            },
        });
        await runtime.initialize([], 'fonts-1');
        order.push('probe');
        await runtime.getCapabilities();
        expect(order).toEqual(['apply fonts-1', 'probe']);
        runtime.dispose();
    });
});

describe('a document layout Worker that fails on its own', () => {
    it('fails its requests at once, instead of waiting for their timeout', async () => {
        const workers: EventTarget[] = [];
        const service = new DocsLayoutWorkerClientService(() => {
            const worker = Object.assign(new EventTarget(), { postMessage: () => undefined, terminate: () => undefined });
            workers.push(worker);
            return worker as unknown as Worker;
        }, 60_000, []);
        const initialization = service.initialize();
        await vi.waitFor(() => expect(workers).toHaveLength(1));
        // its script was refused, or threw at its top level
        workers[0].dispatchEvent(new Event('error'));
        await expect(initialization).rejects.toThrow('Document layout Worker failed');
        service.dispose();
    });
});
