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

import type { ICustomRangeForInterceptor } from '@univerjs/core';
import type { IDocsCustomBlockRenderViewport, IDocumentLayoutMap, IDocumentLayoutPageRange } from '@univerjs/engine-render';
import type { IMessageProtocol } from '@univerjs/rpc';
import { DocumentDataModel, LocaleService, requestImmediateMacroTask, Tools } from '@univerjs/core';
import {
    DocumentLayoutSession,
    FontCache,
    setDocsCustomBlockRenderViewportProvider,
} from '@univerjs/engine-render/worker';
import { ChannelService, fromModule } from '@univerjs/rpc';
import { Observable, share } from 'rxjs';
import type {
    IDocLayoutCancelRequest,
    IDocLayoutCreateSessionRequest,
    IDocLayoutCustomRangePresentationEntry,
    IDocLayoutDisposeMountRequest,
    IDocLayoutDisposeSessionRequest,
    IDocLayoutMapRequest,
    IDocLayoutMountIdentity,
    IDocLayoutPageRequest,
    IDocLayoutPageResult,
    IDocLayoutPerformanceMetrics,
    IDocLayoutStartRequest,
    IDocLayoutStartResult,
    IDocLayoutStepRequest,
    IDocLayoutStepResult,
} from '../services/doc-layout-executor.service';
import type { IDocsLayoutFontFace } from './config/config';
import type { IDocsLayoutWorkerCapabilities, IDocsLayoutWorkerOptions, IDocsLayoutWorkerRuntime } from './protocol';
import { DocLayoutExecutorType, DocLayoutSessionStatus } from '../services/doc-layout-executor.service';
import { DocsLayoutFontLoader } from './font-loader';
import { DocsLayoutWorkerPerformanceTracker } from './performance-tracker';
import { DOCS_LAYOUT_WORKER_CHANNEL, DOCS_LAYOUT_WORKER_PROTOCOL_VERSION } from './protocol';

const FONT_PROBE_CONTENT = 'Univer 文档 Worker 0123456789';
const FONT_PROBE_STYLE = '16px Arial';
/** The pages a layout from the map lays out from the one asked for: a window of the presentation. */
const MAP_WINDOW_PAGES = 5;

function yieldForWorkerMessage(): Promise<void> {
    return new Promise((resolve) => {
        requestImmediateMacroTask(() => resolve());
    });
}

interface IDocsLayoutWorkerSession {
    sessionEpoch: number;
    dataModel: DocumentDataModel;
    layoutSessions: Map<string, IDocsLayoutWorkerMount>;
    localeService: LocaleService;
    modelRevision: number;
    customRangePresentations: Map<string, IDocLayoutCustomRangePresentationEntry>;
}

interface IDocsLayoutWorkerMount {
    mountId: string;
    layoutSession: DocumentLayoutSession;
    customBlockViewports: Record<string, IDocsCustomBlockRenderViewport>;
    metricsRevision: number;
    mountEpoch: number;
    viewportEpoch: number;
    activeGeneration: number | null;
    cancelledGeneration: number | null;
    /** The host fonts the mount was laid out with: a mount of earlier fonts starts again from a new layout. */
    hostFontEpoch: number;
    /**
     * The map of the pages the mount opened with (IDocLayoutStartOptions.layoutMap), the session that lays pages out
     * from it while the layout of the document has not reached them, and whether the layout runs behind the pages of
     * the map (its publications then never take the pages after them off the presentation).
     */
    layoutMap: IDocumentLayoutMap | null;
    mapSession: DocumentLayoutSession | null;
    behindMap: boolean;
    fullPageRanges: IDocumentLayoutPageRange[] | null;
}

function createDocsLayoutWorkerMessageProtocol(
    performanceTracker: DocsLayoutWorkerPerformanceTracker
): IMessageProtocol {
    return {
        send(message: unknown): void {
            const startedAt = Tools.now();
            postMessage(message);
            performanceTracker.recordResponse(message, Tools.now() - startedAt);
        },
        onMessage: new Observable<unknown>((subscriber) => {
            const handler = (event: MessageEvent) => subscriber.next(event.data);
            addEventListener('message', handler);
            return () => removeEventListener('message', handler);
        }).pipe(share()),
    };
}

function getCustomRangePresentationKey(
    entry: Pick<IDocLayoutCustomRangePresentationEntry, 'segmentId' | 'rangeId'>
): string {
    return JSON.stringify([entry.segmentId, entry.rangeId]);
}

function applyRecordPatch<T>(
    target: Record<string, T>,
    patch: { removals: string[]; upserts: Record<string, T> } | undefined
): void {
    if (patch == null) {
        return;
    }
    for (const key of patch.removals) {
        delete target[key];
    }
    Object.assign(target, patch.upserts);
}

export class DocsLayoutWorkerRuntime implements IDocsLayoutWorkerRuntime {
    private readonly _sessions = new Map<string, IDocsLayoutWorkerSession>();
    private readonly _fontLoader = new DocsLayoutFontLoader();
    /** Counts the host font states applied (IDocsLayoutWorkerHostFonts). */
    private _hostFontEpoch = 0;
    /** The application of the last host font state: every request waits for it. */
    private _hostFontsApplied: Promise<void> = Promise.resolve();
    readonly type = DocLayoutExecutorType.WORKER;

    constructor(
        private readonly _performanceTracker = new DocsLayoutWorkerPerformanceTracker(),
        private readonly _options: IDocsLayoutWorkerOptions = {}
    ) {}

    /**
     * Installs the state of the host fonts a request carries, before anything is measured with them, and forgets what
     * was measured with the earlier ones. A state without a host applier is an error of the host: the Worker would
     * measure with other fonts than the page.
     */
    private async _applyHostFonts(state: unknown): Promise<void> {
        if (state === undefined) {
            return this._hostFontsApplied;
        }
        const hostFonts = this._options.hostFonts;
        if (hostFonts == null) {
            throw new Error('Document layout Worker received host fonts but has no host font applier.');
        }
        const applied = this._hostFontsApplied.then(async () => {
            await hostFonts.apply(state);
            this._hostFontEpoch++;
            FontCache.invalidateMetrics(() => true);
            FontCache.invalidateFontFileMetrics();
        });
        // A failed state fails the request that carried it; the next state is still applied.
        this._hostFontsApplied = applied.catch(() => undefined);
        return applied;
    }

    async initialize(fontFaces: IDocsLayoutFontFace[] = [], hostFontState?: unknown): Promise<void> {
        await this._fontLoader.load(fontFaces);
        await this._applyHostFonts(hostFontState);
    }

    async getCapabilities(): Promise<IDocsLayoutWorkerCapabilities> {
        const metrics = FontCache.getMeasureText(FONT_PROBE_CONTENT, FONT_PROBE_STYLE);
        return {
            protocolVersion: DOCS_LAYOUT_WORKER_PROTOCOL_VERSION,
            executor: DocLayoutExecutorType.WORKER,
            offscreenCanvas: typeof OffscreenCanvas !== 'undefined',
            structuredClone: typeof structuredClone === 'function',
            fontProbe: {
                content: FONT_PROBE_CONTENT,
                font: FONT_PROBE_STYLE,
                width: metrics.width,
                actualBoundingBoxAscent: metrics.actualBoundingBoxAscent,
                actualBoundingBoxDescent: metrics.actualBoundingBoxDescent,
            },
        };
    }

    async recover(): Promise<void> {
        for (const session of this._sessions.values()) {
            for (const mount of session.layoutSessions.values()) {
                mount.layoutSession.dispose();
            }
        }
        this._sessions.clear();
    }

    async createSession(request: IDocLayoutCreateSessionRequest): Promise<void> {
        if (typeof OffscreenCanvas === 'undefined') {
            throw new Error('Document layout Worker requires OffscreenCanvas text measurement support.');
        }
        await this._applyHostFonts(request.hostFontState);

        const currentSession = this._sessions.get(request.unitId);
        if (currentSession != null && request.sessionEpoch < currentSession.sessionEpoch) {
            return;
        }
        this._disposeSession(request.unitId);

        FontCache.setNormalLineHeightCache(request.normalFontLineHeights ?? {});
        FontCache.setFontLineMetricsCache(request.fontLineMetrics ?? {});
        const dataModel = new DocumentDataModel(request.snapshot);
        const localeService = new LocaleService();
        if (request.localeData != null) {
            localeService.load({ [request.locale]: request.localeData });
        }
        localeService.setLocale(request.locale);
        localeService.setDirection(request.direction);
        this._sessions.set(request.unitId, {
            sessionEpoch: request.sessionEpoch,
            dataModel,
            layoutSessions: new Map(),
            localeService,
            modelRevision: request.modelRevision,
            customRangePresentations: new Map(),
        });
    }

    async startLayout(request: IDocLayoutStartRequest): Promise<IDocLayoutStartResult> {
        await this._applyHostFonts(request.hostFontState);
        const session = this._sessions.get(request.unitId);
        if (session == null) {
            return { status: DocLayoutSessionStatus.NOT_FOUND };
        }

        if (session.modelRevision !== request.baseRevision) {
            return {
                status: DocLayoutSessionStatus.RESNAPSHOT_REQUIRED,
                modelRevision: session.modelRevision,
            };
        }

        if (!this._applyMutations(session, request)) {
            return {
                status: DocLayoutSessionStatus.RESNAPSHOT_REQUIRED,
                modelRevision: session.modelRevision,
            };
        }

        FontCache.setNormalLineHeightCache(request.normalFontLineHeights ?? {});
        FontCache.setFontLineMetricsCache(request.fontLineMetrics ?? {});

        this._updateCustomRangePresentations(session, request);
        this._applyCustomRangePresentations(session.dataModel, Array.from(session.customRangePresentations.values()));

        let mount = session.layoutSessions.get(request.mountId);
        if (
            mount != null && (
                request.mountEpoch < mount.mountEpoch ||
                (request.mountEpoch === mount.mountEpoch && request.viewportEpoch < mount.viewportEpoch)
            )
        ) {
            return { status: DocLayoutSessionStatus.SUPERSEDED };
        }
        if (mount != null && (request.mountEpoch > mount.mountEpoch || mount.hostFontEpoch !== this._hostFontEpoch)) {
            mount.layoutSession.dispose();
            session.layoutSessions.delete(request.mountId);
            mount = undefined;
        }
        if (mount == null) {
            const customBlockViewports = { ...request.customBlockViewports };
            applyRecordPatch(customBlockViewports, request.customBlockViewportPatch);
            mount = {
                mountId: request.mountId,
                layoutSession: new DocumentLayoutSession(session.dataModel, session.localeService),
                customBlockViewports,
                metricsRevision: request.metricsRevision,
                mountEpoch: request.mountEpoch,
                viewportEpoch: request.viewportEpoch,
                activeGeneration: null,
                cancelledGeneration: null,
                hostFontEpoch: this._hostFontEpoch,
                layoutMap: null,
                mapSession: null,
                behindMap: false,
                fullPageRanges: null,
            };
            session.layoutSessions.set(request.mountId, mount);
        } else {
            if (request.customBlockViewports != null) {
                mount.customBlockViewports = { ...request.customBlockViewports };
            }
            applyRecordPatch(mount.customBlockViewports, request.customBlockViewportPatch);
            mount.metricsRevision = request.metricsRevision;
            mount.viewportEpoch = request.viewportEpoch;
        }
        mount.fullPageRanges = request.fullPageRanges ?? null;
        mount.layoutSession.setFullPageRanges(mount.fullPageRanges);
        // An initial layout opens with the map it brings, or with none.
        let mapStart: { publication: IDocLayoutStepResult['publication']; mismatch: string | null } | null = null;
        if (request.reason === 'initial') {
            this._dropLayoutMap(mount);
            mount.layoutMap = request.layoutMap ?? null;
            mapStart = mount.layoutMap == null ? null : this._layoutPageFromMap(session, mount, request.layoutMapPageIndex ?? 0);
        }
        const generation = mount.layoutSession.start({
            waitForHyphenationPatterns: true,
            reason: request.reason,
            anchor: request.anchor,
            priorityAnchor: request.priorityAnchor,
            invalidation: request.invalidation,
            modernPageWidth: request.modernPageWidth,
            modernHorizontalMargin: request.modernHorizontalMargin,
        });
        mount.activeGeneration = generation;
        mount.cancelledGeneration = null;
        mount.behindMap = mapStart?.publication != null;
        if (mapStart?.publication != null && mount.layoutMap != null) {
            // Every page of the map at its size, those in view laid out from it: the layout of the document goes on
            // behind them from its first page with the next requests.
            const progress = mount.layoutSession.getProgress()!;
            const pageCount = mount.layoutMap.pageCount;
            return {
                status: DocLayoutSessionStatus.ACCEPTED,
                step: {
                    progress: {
                        ...progress,
                        didPublish: true,
                        didPublishAnchor: false,
                        anchorReady: true,
                        interactionWindowComplete: true,
                        complete: false,
                        cancelled: false,
                        publishedPageCount: pageCount,
                        pageCount,
                        estimatedPageCount: pageCount,
                    },
                    publication: mapStart.publication,
                    unitId: session.dataModel.getUnitId(),
                    mountId: mount.mountId,
                    mountEpoch: mount.mountEpoch,
                    viewportEpoch: mount.viewportEpoch,
                    modelRevision: session.modelRevision,
                    metricsRevision: mount.metricsRevision,
                    layoutMap: { used: true, mismatch: null },
                },
            };
        }
        const step = await this._runLayoutStep(session, mount, generation, request.budgetMs);
        return {
            status: DocLayoutSessionStatus.ACCEPTED,
            step: mapStart == null ? step : { ...step, layoutMap: { used: false, mismatch: mapStart.mismatch } },
        };
    }

    /**
     * Lays the page `pageIndex` out from the map of the mount (DocumentLayoutSession.startFromLayoutMap), in a session
     * of its own: the publication of every page of the map, or the reason the layout disagrees with the map, which is
     * then dropped.
     */
    private _layoutPageFromMap(
        session: IDocsLayoutWorkerSession,
        mount: IDocsLayoutWorkerMount,
        pageIndex: number
    ): { publication: IDocLayoutStepResult['publication']; mismatch: string | null } {
        const map = mount.layoutMap;
        if (map == null) {
            return { publication: null, mismatch: 'no map' };
        }
        mount.mapSession ??= new DocumentLayoutSession(session.dataModel, session.localeService);
        const mapSession = mount.mapSession;
        mapSession.setFullPageRanges(mount.fullPageRanges);
        const generation = mapSession.startFromLayoutMap(map, pageIndex);
        if (generation == null) {
            this._dropLayoutMap(mount);
            return { publication: null, mismatch: 'the map has no clean start before the page' };
        }
        let mismatch: string | null = null;
        for (let slice = 0; slice < 10_000; slice++) {
            const result = this._runWithCustomBlockViewports(session, mount, () => mapSession.stepFromLayoutMap(generation, 50));
            if (result.progress.done) {
                mismatch = result.progress.mismatch;
                break;
            }
        }
        if (mismatch != null) {
            this._dropLayoutMap(mount);
            return { publication: null, mismatch };
        }
        return { publication: this._runWithCustomBlockViewports(session, mount, () => mapSession.collectMapPublication()), mismatch: null };
    }

    private _dropLayoutMap(mount: IDocsLayoutWorkerMount): void {
        mount.layoutMap = null;
        mount.behindMap = false;
        mount.mapSession?.dispose();
        mount.mapSession = null;
    }

    private _applyMutations(
        session: IDocsLayoutWorkerSession,
        request: IDocLayoutStartRequest
    ): boolean {
        for (const mutation of request.mutations) {
            if (
                mutation.baseRevision !== session.modelRevision ||
                mutation.modelRevision !== mutation.baseRevision + 1
            ) {
                return false;
            }
            session.dataModel.apply(mutation.actions);
            session.modelRevision = mutation.modelRevision;
        }
        if (session.modelRevision !== request.modelRevision) {
            return false;
        }
        if (request.mutations.length > 0) {
            for (const mount of session.layoutSessions.values()) {
                mount.activeGeneration = null;
                mount.cancelledGeneration = null;
                mount.layoutSession.resetDataModel(session.dataModel);
                // the map was of the content before the edit
                this._dropLayoutMap(mount);
            }
        }
        return true;
    }

    private _applyCustomRangePresentations(
        dataModel: DocumentDataModel,
        presentations: IDocLayoutStartRequest['customRangePresentations']
    ): void {
        const rangeMaps = new Map<string, Map<string, ICustomRangeForInterceptor>>();
        const segmentModels = [
            ['', dataModel] as const,
            ...dataModel.headerModelMap,
            ...dataModel.footerModelMap,
            ...dataModel.noteModelMap,
        ];
        for (const [segmentId, segmentModel] of segmentModels) {
            const rangeMap = new Map<string, ICustomRangeForInterceptor>();
            for (const range of segmentModel.getBody()?.customRanges ?? []) {
                const workerRange = range as ICustomRangeForInterceptor;
                delete workerRange.active;
                delete workerRange.glyphAscentEm;
                delete workerRange.glyphDescentEm;
                delete workerRange.glyphWidthEm;
                delete workerRange.show;
                if (!rangeMap.has(range.rangeId)) {
                    rangeMap.set(range.rangeId, workerRange);
                }
            }
            rangeMaps.set(segmentId, rangeMap);
        }
        for (const { segmentId, rangeId, presentation } of presentations ?? []) {
            const rangeMap = rangeMaps.get(segmentId);
            const range = rangeMap?.get(rangeId);
            if (range != null) {
                Object.assign(range, presentation);
                rangeMap?.delete(rangeId);
            }
        }
    }

    private _updateCustomRangePresentations(
        session: IDocsLayoutWorkerSession,
        request: IDocLayoutStartRequest
    ): void {
        if (request.customRangePresentations != null) {
            session.customRangePresentations.clear();
            for (const entry of request.customRangePresentations) {
                const key = getCustomRangePresentationKey(entry);
                if (!session.customRangePresentations.has(key)) {
                    session.customRangePresentations.set(key, entry);
                }
            }
        }
        for (const removal of request.customRangePresentationPatch?.removals ?? []) {
            session.customRangePresentations.delete(getCustomRangePresentationKey(removal));
        }
        for (const entry of request.customRangePresentationPatch?.upserts ?? []) {
            session.customRangePresentations.set(getCustomRangePresentationKey(entry), entry);
        }
    }

    async stepLayout(request: IDocLayoutStepRequest): Promise<IDocLayoutStepResult> {
        const session = this._getSession(request.unitId);
        const mount = this._getLayoutMount(session, request);
        if (request.fullPageRanges !== undefined) {
            mount.layoutSession.setFullPageRanges(request.fullPageRanges);
        }
        return await this._runLayoutStep(session, mount, request.generation, request.budgetMs);
    }

    async publishBacklog(request: Omit<IDocLayoutStepRequest, 'budgetMs'>): Promise<IDocLayoutStepResult> {
        const session = this._getSession(request.unitId);
        const mount = this._getLayoutMount(session, request);
        if (request.fullPageRanges !== undefined) {
            mount.layoutSession.setFullPageRanges(request.fullPageRanges);
        }
        return this._runWithCustomBlockViewports(session, mount, () => ({
            ...mount.layoutSession.publishBacklog(request.generation),
            unitId: request.unitId,
            mountId: request.mountId,
            mountEpoch: mount.mountEpoch,
            viewportEpoch: mount.viewportEpoch,
            modelRevision: session.modelRevision,
            metricsRevision: mount.metricsRevision,
        }));
    }

    async getLayoutPage(request: IDocLayoutPageRequest): Promise<IDocLayoutPageResult> {
        const session = this._getSession(request.unitId);
        const mount = this._getLayoutMount(session, request);
        // A page the layout has not reached yet comes from the map of the mount, laid out without the pages before it.
        const progress = mount.layoutSession.getProgress();
        const reached = progress == null || progress.complete || request.pageIndex < progress.publishedPageCount;
        let page = reached ? mount.layoutSession.getPage(request.pageIndex) : null;
        if (page == null && mount.layoutMap != null && !reached) {
            const mapPage = mount.mapSession?.getPage(request.pageIndex) ?? null;
            if (mapPage != null) {
                page = mapPage;
            } else if (
                // the pages after it too, as far as a window of the presentation goes: a window asks for them next,
                // and each layout from the map starts again from the clean start before its target
                this._layoutPageFromMap(session, mount, Math.min(mount.layoutMap.pageCount - 1, request.pageIndex + MAP_WINDOW_PAGES - 1)).mismatch == null
            ) {
                page = mount.mapSession?.getPage(request.pageIndex) ?? null;
            }
        }
        return {
            ...request,
            modelRevision: session.modelRevision,
            metricsRevision: mount.metricsRevision,
            page,
        };
    }

    async getLayoutMap(request: IDocLayoutMapRequest): Promise<IDocumentLayoutMap | null> {
        const session = this._sessions.get(request.unitId);
        const mount = session?.layoutSessions.get(request.mountId);
        if (
            session == null ||
            mount == null ||
            session.modelRevision !== request.modelRevision ||
            mount.mountEpoch !== request.mountEpoch
        ) {
            return null;
        }
        const progress = mount.layoutSession.getProgress();
        if (progress != null && !progress.complete) {
            return null;
        }
        return mount.layoutSession.getLayoutMap();
    }

    async cancelLayout(request: IDocLayoutCancelRequest): Promise<void> {
        const mount = this._sessions.get(request.unitId)?.layoutSessions.get(request.mountId);
        if (
            mount?.mountEpoch === request.mountEpoch &&
            mount.viewportEpoch === request.viewportEpoch
        ) {
            if (request.generation == null || request.generation === mount.activeGeneration) {
                mount.cancelledGeneration = request.generation ?? mount.activeGeneration;
            }
            mount.layoutSession.cancel(request.generation);
        }
    }

    async getPerformanceMetrics(
        unitId: string
    ): Promise<Omit<IDocLayoutPerformanceMetrics, 'hydrationMs'>> {
        return this._performanceTracker.getMetrics(unitId);
    }

    async resetPerformanceMetrics(unitId: string): Promise<void> {
        this._performanceTracker.reset(unitId);
    }

    async disposeLayoutMount(request: IDocLayoutDisposeMountRequest): Promise<void> {
        const session = this._sessions.get(request.unitId);
        const mount = session?.layoutSessions.get(request.mountId);
        if (
            session == null ||
            mount == null ||
            mount.mountEpoch !== request.mountEpoch ||
            mount.viewportEpoch !== request.viewportEpoch
        ) {
            return;
        }

        session.layoutSessions.delete(request.mountId);
        mount.activeGeneration = null;
        mount.layoutSession.dispose();
    }

    async disposeSession(request: IDocLayoutDisposeSessionRequest): Promise<void> {
        const session = this._sessions.get(request.unitId);
        if (session?.sessionEpoch !== request.sessionEpoch) {
            return;
        }
        this._disposeSession(request.unitId);
        this._performanceTracker.reset(request.unitId);
    }

    dispose(): void {
        this._fontLoader.dispose();
        for (const unitId of this._sessions.keys()) {
            this._disposeSession(unitId);
        }
        this._performanceTracker.resetAll();
    }

    private _getSession(unitId: string): IDocsLayoutWorkerSession {
        const session = this._sessions.get(unitId);
        if (session == null) {
            throw new Error(`Document layout Worker session not found for unit "${unitId}".`);
        }
        return session;
    }

    private _getLayoutMount(
        session: IDocsLayoutWorkerSession,
        request: IDocLayoutMountIdentity
    ): IDocsLayoutWorkerMount {
        const mount = session.layoutSessions.get(request.mountId);
        if (mount == null) {
            throw new Error(`Document layout Worker mount not found: "${request.mountId}".`);
        }
        if (
            mount.mountEpoch !== request.mountEpoch ||
            mount.viewportEpoch !== request.viewportEpoch
        ) {
            throw new Error(`Document layout Worker rejected a stale mount publication: "${request.mountId}".`);
        }
        return mount;
    }

    private async _runLayoutStep(
        session: IDocsLayoutWorkerSession,
        mount: IDocsLayoutWorkerMount,
        generation: number,
        budgetMs: number
    ): Promise<IDocLayoutStepResult> {
        const result = this._runWithCustomBlockViewports(session, mount, () => ({
            // The budget of the request bounds the step: a fixed count of blocks made every request a few milliseconds
            // of layout, and the Worker waited for the page between thousands of them.
            ...mount.layoutSession.step(generation, budgetMs),
            unitId: session.dataModel.getUnitId(),
            mountId: mount.mountId,
            mountEpoch: mount.mountEpoch,
            viewportEpoch: mount.viewportEpoch,
            modelRevision: session.modelRevision,
            metricsRevision: mount.metricsRevision,
        }));
        await yieldForWorkerMessage();
        if (
            mount.activeGeneration === generation &&
            mount.cancelledGeneration !== generation
        ) {
            return result;
        }

        return this._runWithCustomBlockViewports(session, mount, () => ({
            ...mount.layoutSession.step(generation, 0, 1),
            unitId: session.dataModel.getUnitId(),
            mountId: mount.mountId,
            mountEpoch: mount.mountEpoch,
            viewportEpoch: mount.viewportEpoch,
            modelRevision: session.modelRevision,
            metricsRevision: mount.metricsRevision,
        }));
    }

    private _runWithCustomBlockViewports<T>(
        session: IDocsLayoutWorkerSession,
        mount: IDocsLayoutWorkerMount,
        run: () => T
    ): T {
        const unregister = setDocsCustomBlockRenderViewportProvider((unitId, blockId) =>
            unitId === session.dataModel.getUnitId() ? mount.customBlockViewports[blockId] : null
        );
        try {
            return run();
        } finally {
            unregister();
        }
    }

    private _disposeSession(unitId: string): void {
        const session = this._sessions.get(unitId);
        if (session == null) {
            return;
        }

        this._sessions.delete(unitId);
        for (const mount of session.layoutSessions.values()) {
            mount.activeGeneration = null;
            mount.layoutSession.dispose();
        }
        session.layoutSessions.clear();
        session.dataModel.dispose();
        session.localeService.dispose();
    }
}

class DocsLayoutWorkerChannelService extends ChannelService {
    constructor(protocol: IMessageProtocol, private readonly _runtime: DocsLayoutWorkerRuntime) {
        super(protocol);
    }

    override dispose(): void {
        this._runtime.dispose();
        super.dispose();
    }
}

export function startDocsLayoutWorker(options: IDocsLayoutWorkerOptions = {}): ChannelService {
    const performanceTracker = new DocsLayoutWorkerPerformanceTracker();
    const runtime = new DocsLayoutWorkerRuntime(performanceTracker, options);
    const channelService = new DocsLayoutWorkerChannelService(createDocsLayoutWorkerMessageProtocol(performanceTracker), runtime);
    channelService.registerChannel(
        DOCS_LAYOUT_WORKER_CHANNEL,
        fromModule(runtime)
    );
    return channelService;
}
