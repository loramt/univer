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

import type { DocumentDataModel, LocaleService, Nullable } from '@univerjs/core';
import { Disposable } from '@univerjs/core';
import type { IDocumentSkeletonCached, IDocumentSkeletonPage } from './basics/i-document-skeleton-cached';
import type { IDocumentLayoutMapProgress } from './components/docs/layout/doc-skeleton';
import type {
    IDocumentSkeletonContinuousSnapshot,
    IDocumentSkeletonPagePatch,
} from './components/docs/layout/document-layout-page-patch';
import type {
    IDocumentLayoutGeometryPublication,
    IDocumentLayoutPagePublication,
    IDocumentLayoutResourcePublication,
} from './components/docs/layout/document-layout-publication';
import type {
    DocumentLayoutReason,
    IDocumentLayoutInvalidation,
    IDocumentLayoutPageRange,
    IDocumentLayoutProgress,
} from './components/docs/layout/document-layout-types';
import type { IDocumentLayoutMap } from './components/docs/layout/layout-map';
import { DocumentSkeleton } from './components/docs/layout/doc-skeleton';
import {
    hydrateDocumentSkeletonPage,
    serializeDocumentSkeletonContinuousBlock,
    serializeDocumentSkeletonPage,
    serializeDocumentSkeletonPagePlaceholder,
} from './components/docs/layout/document-layout-page-patch';
import { DocumentViewModel } from './components/docs/view-model/document-view-model';

const MAX_PAGES_PER_PUBLICATION = 4;
/** The placeholders a publication sends at most besides its whole pages: a few bytes each. */
const MAX_PLACEHOLDER_PAGES_PER_PUBLICATION = 256;
/** The time a step of the completion backlog spends comparing pages published before the end of the layout. */
const REVISION_CHECK_BUDGET_MS = 8;

export interface IDocumentLayoutSessionStartOptions {
    reason?: DocumentLayoutReason;
    anchor?: number;
    priorityAnchor?: number;
    invalidation?: IDocumentLayoutInvalidation;
    waitForHyphenationPatterns?: boolean;
    modernPageWidth?: number;
    modernHorizontalMargin?: number;
}

export interface IDocumentLayoutStepResult {
    progress: IDocumentLayoutProgress;
    publication: IDocumentLayoutGeometryPublication | null;
}

/** A slice of a layout started from a layout map (DocumentLayoutSession.stepFromLayoutMap). */
export interface IDocumentLayoutMapStepResult {
    progress: IDocumentLayoutMapProgress;
    /** Pages by index: every page of the map at the first slice (placeholders), the laid-out pages at the last. */
    publication: IDocumentLayoutGeometryPublication | null;
}

export interface IDocumentLayoutPageResolution {
    pageIndex: number;
    pageNumber: number;
    startOffset: number;
    endOffset: number;
}

/**
 * Worker-safe owner of the document view model and incremental layout state.
 * Scheduling, transport, presentation and model revision ordering belong to callers.
 */
export class DocumentLayoutSession extends Disposable {
    private readonly _viewModel: DocumentViewModel;
    private readonly _skeleton: DocumentSkeleton;
    private _lastPublishedPageCount = 0;
    private _paginationRevision = 0;
    private _layoutReason: DocumentLayoutReason = 'initial';
    private _didPublishEditAnchor = false;
    private _continuousPageSnapshot: IDocumentSkeletonContinuousSnapshot | null = null;
    private _continuousReplacementOffset: number | undefined;
    private readonly _publishedHeaderPages = new Map<string, Map<number | string, IDocumentSkeletonPage>>();
    private readonly _publishedFooterPages = new Map<string, Map<number | string, IDocumentSkeletonPage>>();
    private _resetPublishedResources = true;
    private _pendingPaginatedCompletion: IDocumentLayoutProgress | null = null;
    /** Pages already sent that the layout changed afterwards: they are sent again with the next publication. */
    private readonly _revisedPageIndexes = new Set<number>();
    /**
     * The pages the presentation shows or is about to show (setFullPageRanges): sent whole, the others as placeholders,
     * which it asks for with getPage. Null sends every page whole.
     */
    private _fullPageRanges: IDocumentLayoutPageRange[] | null = null;

    constructor(dataModel: DocumentDataModel, localeService: LocaleService) {
        super();
        this._viewModel = new DocumentViewModel(dataModel);
        this._skeleton = DocumentSkeleton.create(this._viewModel, localeService, {
            isolateIncrementalPublications: false,
        });
    }

    start(options?: IDocumentLayoutSessionStartOptions): number {
        this._lastPublishedPageCount = 0;
        this._layoutReason = options?.reason ?? 'initial';
        this._paginationRevision = 0;
        this._didPublishEditAnchor = false;
        this._publishedHeaderPages.clear();
        this._publishedFooterPages.clear();
        this._resetPublishedResources = true;
        this._pendingPaginatedCompletion = null;
        this._revisedPageIndexes.clear();
        // The pages the last layout changed after publishing them, not compared yet: sent again by this layout.
        while (this._skeleton.hasPendingRevisionChecks()) {
            for (const pageIndex of this._skeleton.checkRevisedPages(Number.POSITIVE_INFINITY).revised) {
                this._revisedPageIndexes.add(pageIndex);
            }
        }
        if (options?.reason !== 'edit') {
            this._continuousPageSnapshot = null;
        }
        this._continuousReplacementOffset = options?.reason === 'edit'
            ? options.invalidation?.oldStart ?? options.anchor
            : undefined;
        const generation = this._skeleton.startIncrementalLayout({
            ...options,
            reuseUnaffectedTail: true,
        });
        const progress = this._skeleton.getLayoutProgress();
        this._lastPublishedPageCount = progress?.mode === 'paginated'
            ? progress.publishedPageCount
            : 0;
        return generation;
    }

    step(
        generation: number,
        budgetMs = 8,
        maxWorkUnits = Number.POSITIVE_INFINITY
    ): IDocumentLayoutStepResult {
        if (this._pendingPaginatedCompletion?.generation === generation) {
            return this._publishPaginatedCompletionBacklog();
        }
        return this._collectPublications(
            this._skeleton.stepIncrementalLayout(generation, budgetMs, maxWorkUnits)
        );
    }

    publishBacklog(generation: number): IDocumentLayoutStepResult {
        if (this._pendingPaginatedCompletion?.generation === generation) {
            return this._publishPaginatedCompletionBacklog();
        }
        return this._collectPublications(this._skeleton.publishIncrementalLayoutBacklog(generation));
    }

    /**
     * The pages to send whole from now on: those the presentation shows or is about to show. The others go as
     * placeholders (their size, where they start and end), four whole pages and up to 256 placeholders a publication.
     */
    setFullPageRanges(ranges: readonly IDocumentLayoutPageRange[] | null): void {
        this._fullPageRanges = ranges == null ? null : ranges.map(({ startPageIndex, endPageIndex }) => ({ startPageIndex, endPageIndex }));
    }

    private _isFullPage(pageIndex: number): boolean {
        return this._fullPageRanges == null ||
            this._fullPageRanges.some((range) => pageIndex >= range.startPageIndex && pageIndex <= range.endPageIndex);
    }

    private _serializePage(pageIndex: number, page: IDocumentSkeletonPage): IDocumentSkeletonPagePatch {
        // a page not laid out (a placeholder of a layout map) goes as a placeholder the presentation asks for
        return this._isFullPage(pageIndex) && !page.isLayoutPlaceholder
            ? serializeDocumentSkeletonPage(page, true)
            : serializeDocumentSkeletonPagePlaceholder(page);
    }

    /** Where a publication from `from` ends, before `limit`: after at most four whole pages and 256 placeholders. */
    private _publicationEnd(from: number, limit: number): number {
        if (this._fullPageRanges == null) {
            return Math.min(limit, from + MAX_PAGES_PER_PUBLICATION);
        }
        let whole = 0;
        let end = from;
        while (end < limit && end - from < MAX_PAGES_PER_PUBLICATION + MAX_PLACEHOLDER_PAGES_PER_PUBLICATION) {
            if (this._isFullPage(end)) {
                if (whole === MAX_PAGES_PER_PUBLICATION) {
                    break;
                }
                whole++;
            }
            end++;
        }
        return end;
    }

    /** The layout map of the last complete layout, plain JSON (layout-map.ts); null without one. */
    getLayoutMap(): IDocumentLayoutMap | null {
        return this._skeleton.getLayoutMap();
    }

    /**
     * Starts laying the document out from a layout map, up to page `pageIndex` (DocumentSkeleton.startLayoutFromMap).
     * Returns the generation, or null when the map cannot be used.
     */
    startFromLayoutMap(map: IDocumentLayoutMap, pageIndex: number): number | null {
        this._pendingPaginatedCompletion = null;
        this._resetPublishedResources = true;
        this._publishedHeaderPages.clear();
        this._publishedFooterPages.clear();
        this._lastPublishedPageCount = 0;
        return this._skeleton.startLayoutFromMap(map, pageIndex);
    }

    /**
     * Every page of a layout started from a map as it stands, with its stories: those laid out, the others placeholders
     * of the map (whole only within setFullPageRanges). Null before the first slice of stepFromLayoutMap.
     */
    collectMapPublication(): IDocumentLayoutGeometryPublication | null {
        const skeletonData = this._skeleton.getSkeletonData();
        if (skeletonData == null || skeletonData.pages.length === 0) {
            return null;
        }
        this._resetPublishedResources = true;
        return {
            kind: 'page',
            left: skeletonData.left,
            top: skeletonData.top,
            st: skeletonData.st,
            ...(skeletonData.ed == null ? {} : { ed: skeletonData.ed }),
            pages: skeletonData.pages.map((page, pageIndex) => ({ pageIndex, page: this._serializePage(pageIndex, page) })),
            resources: this._collectResourcePublication(skeletonData, false),
        };
    }

    /** One slice of a layout started from a map; on a mismatch the caller drops the map and lays out normally. */
    stepFromLayoutMap(generation: number, budgetMs = 8): IDocumentLayoutMapStepResult {
        const progress = this._skeleton.stepLayoutFromMap(generation, budgetMs);
        const skeletonData = this._skeleton.getSkeletonData();
        if (!progress.didPublish || skeletonData == null) {
            return { progress, publication: null };
        }
        // A publication without new pages laid out (the first one, or pages laid out before) sends every page of the
        // map, laid out or a placeholder; the others, the pages just laid out.
        const indexes = progress.firstPageIndex < 0
            ? skeletonData.pages.map((_, index) => index)
            : Array.from({ length: progress.lastPageIndex - progress.firstPageIndex + 1 }, (_, offset) => progress.firstPageIndex + offset);
        return {
            progress,
            publication: {
                kind: 'page',
                left: skeletonData.left,
                top: skeletonData.top,
                st: skeletonData.st,
                ...(skeletonData.ed == null ? {} : { ed: skeletonData.ed }),
                pages: indexes.map((pageIndex) => ({ pageIndex, page: this._serializePage(pageIndex, skeletonData.pages[pageIndex]) })),
                resources: this._collectResourcePublication(skeletonData, false),
            },
        };
    }

    getPage(pageIndex: number): IDocumentLayoutPagePublication | null {
        const skeletonData = this._skeleton.getSkeletonData();
        const page = skeletonData?.pages[pageIndex];
        if (skeletonData == null || page == null || page.isLayoutPlaceholder) {
            return null;
        }
        return {
            pageIndex,
            stories: this._storiesOf(skeletonData, [page]),
            page: serializeDocumentSkeletonPage(page, true),
        };
    }

    resolvePageByOffset(offset: number): IDocumentLayoutPageResolution | null {
        const pages = this._skeleton.getSkeletonData()?.pages;
        if (pages == null || offset < 0) {
            return null;
        }
        let low = 0;
        let high = pages.length - 1;
        while (low <= high) {
            const pageIndex = Math.floor((low + high) / 2);
            const page = pages[pageIndex];
            if (offset < page.st) {
                high = pageIndex - 1;
            } else if (offset > page.ed) {
                low = pageIndex + 1;
            } else if (!page.isLayoutPlaceholder) {
                return {
                    pageIndex,
                    pageNumber: page.pageNumber,
                    startOffset: page.st,
                    endOffset: page.ed,
                };
            } else {
                return null;
            }
        }
        return null;
    }

    cancel(generation?: number): void {
        if (generation == null || this._pendingPaginatedCompletion?.generation === generation) {
            this._pendingPaginatedCompletion = null;
        }
        this._skeleton.cancelIncrementalLayout(generation);
    }

    resetDataModel(dataModel: DocumentDataModel): void {
        this.cancel();
        this._viewModel.reset(dataModel);
        this._skeleton.makeDirty(true);
        this._lastPublishedPageCount = 0;
        this._continuousReplacementOffset = undefined;
        this._pendingPaginatedCompletion = null;
    }

    getProgress(): Nullable<IDocumentLayoutProgress> {
        return this._skeleton.getLayoutProgress();
    }

    static hydratePage(
        publication: IDocumentLayoutPagePublication,
        snapshot?: ReturnType<DocumentDataModel['getSnapshot']>
    ): IDocumentSkeletonPage {
        return hydrateDocumentSkeletonPage(publication.page, undefined, snapshot);
    }

    override dispose(): void {
        this._skeleton.dispose();
        super.dispose();
    }

    private _collectPublications(initialProgress: IDocumentLayoutProgress): IDocumentLayoutStepResult {
        let progress = initialProgress;
        // A total-page field can restart pagination within the same generation.
        if ((progress.paginationRevision ?? 0) !== this._paginationRevision) {
            this._paginationRevision = progress.paginationRevision ?? 0;
            this._lastPublishedPageCount = 0;
            this._didPublishEditAnchor = false;
            this._revisedPageIndexes.clear();
        }
        // A layout that went back to an earlier page (a floating object, a kept paragraph) publishes it again: the
        // pages from there are sent again as it publishes them.
        if (progress.mode === 'paginated' && progress.didPublish && !progress.didPublishAnchor && !progress.complete &&
            progress.publishedPageCount < this._lastPublishedPageCount) {
            this._lastPublishedPageCount = progress.publishedPageCount;
        }
        for (const pageIndex of progress.revisedPageIndexes ?? []) {
            if (pageIndex < this._lastPublishedPageCount) {
                this._revisedPageIndexes.add(pageIndex);
            }
        }
        if (!progress.didPublish) {
            return { progress, publication: null };
        }

        // The transport already accepts multiple pages. Drain only computed,
        // stable pages so a long document does not require one visual frame per
        // page. Keep the priority-anchor publication separate and bound hydration.
        while (progress.mode === 'paginated' && !progress.complete && !progress.didPublishAnchor &&
            progress.publishedPageCount < this._publicationEnd(this._lastPublishedPageCount, progress.pageCount - 1)) {
            const next = this._skeleton.publishIncrementalLayoutBacklog(progress.generation);
            if (!next.didPublish || next.cancelled) {
                break;
            }
            const previousPageCount = progress.publishedPageCount;
            progress = next;
            if (progress.publishedPageCount <= previousPageCount) {
                break;
            }
        }

        if (
            progress.complete &&
            progress.mode === 'paginated' &&
            (progress.publishedPageCount > this._lastPublishedPageCount + 1 || this._skeleton.hasPendingRevisionChecks())
        ) {
            this._pendingPaginatedCompletion = progress;
            return this._publishPaginatedCompletionBacklog();
        }

        return this._collectPublication(progress);
    }

    private _publishPaginatedCompletionBacklog(): IDocumentLayoutStepResult {
        const completion = this._pendingPaginatedCompletion;
        if (completion == null) {
            throw new Error('Document layout has no paginated completion backlog.');
        }
        const publishedPageCount = Math.min(
            completion.publishedPageCount,
            completion.didPublishAnchor && !this._didPublishEditAnchor
                ? this._lastPublishedPageCount + 1
                : this._publicationEnd(this._lastPublishedPageCount, completion.publishedPageCount)
        );
        // The pages published before the end that it changed, compared a few at a time.
        const checks = this._skeleton.checkRevisedPages(REVISION_CHECK_BUDGET_MS);
        for (const pageIndex of checks.revised) {
            if (pageIndex < this._lastPublishedPageCount) {
                this._revisedPageIndexes.add(pageIndex);
            }
        }
        const complete = publishedPageCount === completion.publishedPageCount && checks.done;
        const progress: IDocumentLayoutProgress = {
            ...completion,
            publicationRevision: completion.publicationRevision + publishedPageCount,
            didPublish: true,
            didPublishAnchor: completion.didPublishAnchor && !this._didPublishEditAnchor,
            publishedPageCount,
            complete,
        };
        if (complete) {
            this._pendingPaginatedCompletion = null;
        }
        return this._collectPublication(progress);
    }

    private _collectPublication(progress: IDocumentLayoutProgress): IDocumentLayoutStepResult {
        const skeletonData = this._skeleton.getSkeletonData();
        if (skeletonData == null) {
            throw new Error('Document layout reported a publication without skeleton data.');
        }

        const resources = this._collectResourcePublication(skeletonData, progress.complete);

        if (progress.mode === 'continuous') {
            const page = skeletonData.pages[0];
            if (page == null) {
                throw new Error('Continuous document layout reported a publication without a logical page.');
            }
            const { block, snapshot } = serializeDocumentSkeletonContinuousBlock(
                page,
                this._continuousPageSnapshot,
                this._continuousReplacementOffset,
                true
            );
            this._continuousPageSnapshot = snapshot;
            this._continuousReplacementOffset = undefined;
            return {
                progress,
                publication: {
                    kind: 'block',
                    left: skeletonData.left,
                    top: skeletonData.top,
                    st: skeletonData.st,
                    ...(skeletonData.ed == null ? {} : { ed: skeletonData.ed }),
                    block,
                    resources,
                },
            };
        }

        const publishEditAnchor = this._layoutReason === 'edit' &&
            progress.didPublishAnchor &&
            !this._didPublishEditAnchor;
        // A layout that keeps its body for the page fields of its stories publishes again the pages already sent:
        // they go a few at a time, as a backlog does, not all in one message.
        const endPageIndex = progress.complete || publishEditAnchor
            ? progress.publishedPageCount
            : this._publicationEnd(this._lastPublishedPageCount, progress.publishedPageCount);
        if (endPageIndex !== progress.publishedPageCount) {
            progress = { ...progress, publishedPageCount: endPageIndex };
        }
        const startPageIndex = publishEditAnchor
            ? Math.min(this._lastPublishedPageCount, Math.max(0, endPageIndex - 1))
            : this._lastPublishedPageCount;
        const pages = skeletonData.pages
            .slice(startPageIndex, endPageIndex)
            .map((page, offset): IDocumentLayoutPagePublication => ({
                pageIndex: startPageIndex + offset,
                page: this._serializePage(startPageIndex + offset, page),
            }));
        // The pages sent before that the layout changed since, a few with each publication and the rest with the last.
        const revised = [...this._revisedPageIndexes]
            .filter((pageIndex) => pageIndex < startPageIndex)
            .sort((left, right) => left - right)
            .slice(0, progress.complete ? undefined : MAX_PAGES_PER_PUBLICATION);
        for (const pageIndex of revised) {
            this._revisedPageIndexes.delete(pageIndex);
            const page = skeletonData.pages[pageIndex];
            if (page != null) {
                pages.push({ pageIndex, page: this._serializePage(pageIndex, page) });
            }
        }
        this._lastPublishedPageCount = Math.max(this._lastPublishedPageCount, endPageIndex);
        this._didPublishEditAnchor ||= publishEditAnchor;

        return {
            progress,
            publication: {
                kind: 'page',
                left: skeletonData.left,
                top: skeletonData.top,
                st: skeletonData.st,
                ...(skeletonData.ed == null ? {} : { ed: skeletonData.ed }),
                pages,
                resources,
            },
        };
    }

    /** The header and footer pages the given pages are drawn with, serialized. */
    private _storiesOf(
        skeletonData: IDocumentSkeletonCached,
        pages: IDocumentSkeletonPage[]
    ): Pick<IDocumentLayoutResourcePublication, 'skeHeaders' | 'skeFooters'> {
        const pick = (
            source: typeof skeletonData.skeHeaders,
            id: (page: IDocumentSkeletonPage) => string | undefined,
            key: (page: IDocumentSkeletonPage) => number | string | undefined
        ): IDocumentLayoutResourcePublication['skeHeaders'] => {
            const chosen = new Map<string, Map<number | string, IDocumentSkeletonPagePatch>>();
            for (const page of pages) {
                const segmentId = id(page);
                const layoutKey = key(page) ?? page.pageWidth;
                const story = segmentId ? source.get(segmentId)?.get(layoutKey) : undefined;
                if (segmentId == null || story == null) {
                    continue;
                }
                let byKey = chosen.get(segmentId);
                if (byKey == null) {
                    byKey = new Map();
                    chosen.set(segmentId, byKey);
                }
                if (!byKey.has(layoutKey)) {
                    byKey.set(layoutKey, serializeDocumentSkeletonPage(story, true));
                }
            }
            return [...chosen].map(([segmentId, byKey]) => [segmentId, [...byKey]]);
        };
        return {
            skeHeaders: pick(skeletonData.skeHeaders, (page) => page.headerId, (page) => page.headerLayoutKey),
            skeFooters: pick(skeletonData.skeFooters, (page) => page.footerId, (page) => page.footerLayoutKey),
        };
    }

    /**
     * The header and footer pages the pages sent whole are drawn with (setFullPageRanges), by segment and layout key;
     * null, every one, when every page is sent whole.
     */
    private _wholeStoryKeys(skeletonData: IDocumentSkeletonCached): { headers: Set<string>; footers: Set<string> } | null {
        if (this._fullPageRanges == null) {
            return null;
        }
        const headers = new Set<string>();
        const footers = new Set<string>();
        skeletonData.pages.forEach((page, pageIndex) => {
            if (!this._isFullPage(pageIndex) || page.isLayoutPlaceholder) {
                return;
            }
            if (page.headerId) {
                headers.add(`${page.headerId}\u0000${page.headerLayoutKey ?? page.pageWidth}`);
            }
            if (page.footerId) {
                footers.add(`${page.footerId}\u0000${page.footerLayoutKey ?? page.pageWidth}`);
            }
        });
        return { headers, footers };
    }

    private _collectResourcePublication(
        skeletonData: IDocumentSkeletonCached,
        complete: boolean
    ): IDocumentLayoutResourcePublication {
        // Only the stories of the pages sent whole: the others come with their page when it is asked for (getPage).
        const wanted = this._wholeStoryKeys(skeletonData);
        // Width-dependent header/footer pages can be created speculatively while
        // pagination converges and then removed from the final source cache. Delta
        // publications cannot express that removal, so the completion publication
        // is an authoritative resource snapshot rather than another additive patch.
        if (complete) {
            this._publishedHeaderPages.clear();
            this._publishedFooterPages.clear();
        }
        const collect = (
            source: typeof skeletonData.skeHeaders,
            published: Map<string, Map<number | string, IDocumentSkeletonPage>>,
            keys: Set<string> | undefined
        ): IDocumentLayoutResourcePublication['skeHeaders'] => {
            const patches: IDocumentLayoutResourcePublication['skeHeaders'] = [];
            for (const [segmentId, pagesByWidth] of source) {
                let publishedPagesByWidth = published.get(segmentId);
                if (publishedPagesByWidth == null) {
                    publishedPagesByWidth = new Map();
                    published.set(segmentId, publishedPagesByWidth);
                }

                const pagePatches: Array<[number | string, IDocumentSkeletonPagePatch]> = [];
                for (const [width, page] of pagesByWidth) {
                    if (publishedPagesByWidth.get(width) === page || (keys != null && !keys.has(`${segmentId}\u0000${width}`))) {
                        continue;
                    }
                    publishedPagesByWidth.set(width, page);
                    pagePatches.push([width, serializeDocumentSkeletonPage(page, true)]);
                }
                if (pagePatches.length > 0) {
                    patches.push([segmentId, pagePatches]);
                }
            }
            return patches;
        };
        // A complete layout's stories replace those sent before; sent for some pages only, they replace them story by
        // story, and a page asked for later brings its own.
        const reset = (this._resetPublishedResources || complete) && wanted == null;
        this._resetPublishedResources = false;
        return {
            reset,
            skeHeaders: collect(skeletonData.skeHeaders, this._publishedHeaderPages, wanted?.headers),
            skeFooters: collect(skeletonData.skeFooters, this._publishedFooterPages, wanted?.footers),
            skeListLevel: complete
                ? [...(skeletonData.skeListLevel ?? [])].map(([listId, levels]) => [
                    listId,
                    Array.from(
                        levels,
                        (level) => (level ?? []).map(({ bullet, paragraph }) => ({ bullet, paragraph }))
                    ),
                ])
                : null,
            drawingAnchor: complete
                ? [...(skeletonData.drawingAnchor ?? [])].map(([segmentId, anchors]) => [
                    segmentId,
                    [...anchors].map(([paragraphIndex, anchor]) => [
                        paragraphIndex,
                        {
                            paragraphIndex: anchor.paragraphIndex,
                            top: anchor.top,
                            ...(anchor.left == null ? {} : { left: anchor.left }),
                        },
                    ]),
                ])
                : null,
        };
    }
}
