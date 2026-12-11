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

import { resolveDocumentParagraphBullet } from '@univerjs/core';
import type { IDocumentSkeletonCached, IDocumentSkeletonPage } from '../../../basics/i-document-skeleton-cached';
import type { ILayoutContext, IStoryPageCreation } from './tools';
import { createSkeletonPage, getStoryPageCreation, setStoryPageCreation } from './model/page';
import { updateInlineDrawingCoordsAndBorder } from './tools';

/**
 * A document whose headers or footers show PAGE or NUMPAGES fields is laid out once without knowing its page count
 * and the page numbers of every story, then again with them (DocumentSkeleton._prepareFieldCountRetry). The body
 * flow sees the stories only through the page margins they take and the drawings it wraps around: when those are the
 * same on every page, the second pass lays the body out exactly as the first one did, and only the stories change.
 *
 * So the pages of the first pass that show a story are made again, in the same order, in the context of the second
 * pass: the stories are laid out as the second pass would lay them out. If every page has the same frame as in the
 * first pass, the first pass keeps its body and takes the new stories; otherwise the second pass is done in full.
 */
export enum StoryRelayout {
    /** The stories could depend on the body in a way a new layout of the stories alone does not reproduce. */
    NOT_TRIED,
    /** A story takes other room or moves a drawing on some page: the body must be laid out again. */
    CHANGED,
    /** The first pass keeps its body, with the stories of the second pass. */
    REUSED,
}

/**
 * A list in a story counts with the lists of the body around it (the counters are shared): laid out without the
 * body, its numbers could differ from those of a full pass.
 */
function storiesHaveLists(ctx: ILayoutContext): boolean {
    const document = ctx.viewModel.getSnapshot();
    const { headerTreeMap, footerTreeMap } = ctx.docsConfig;
    for (const stories of [headerTreeMap, footerTreeMap]) {
        for (const story of stories?.values() ?? []) {
            for (const paragraph of story.getBody()?.paragraphs ?? []) {
                if (paragraph.bullet != null || resolveDocumentParagraphBullet(document, paragraph) != null) {
                    return true;
                }
            }
        }
    }
    return false;
}

/**
 * Lays out only the stories for the retry of the field count: see StoryRelayout. On REUSED, `retry.skeleton` is the
 * skeleton of the first pass with the stories of the retry, and `retry` can be checked as if it had laid it out.
 * On CHANGED the retry context has laid out stories and must not be used for a full pass.
 */
export function layoutStoriesForFieldRetry(ctx: ILayoutContext, retry: ILayoutContext): StoryRelayout {
    const creations = ctx.storyPageCreations;
    if (
        creations == null ||
        creations.length === 0 ||
        // The pages of the PAGEREF fields of the body changed: the body is laid out again with them.
        retry.fieldReferencePages !== ctx.fieldReferencePages ||
        ctx.headerFooterReferenceResolver != null ||
        retry.headerFooterReferenceResolver != null ||
        (retry.headerFooterReferenceBodies?.size ?? 0) > 0 ||
        storiesHaveLists(ctx)
    ) {
        return StoryRelayout.NOT_TRIED;
    }
    const skeleton = ctx.skeleton;
    const created = new Set(creations.map((creation) => creation.page));
    if (skeleton.pages.some((page) => (page.headerId || page.footerId) && !created.has(page))) {
        return StoryRelayout.NOT_TRIED;
    }

    // The margins a page-count cycle keeps are shared with the first pass: restored if the stories change.
    const minimumMargins = retry.headerFooterMinimumMargins == null ? null : new Map(retry.headerFooterMinimumMargins);
    const probes: IStoryPageCreation[] = [];
    retry.storyPageCreations = probes;
    let same = true;
    try {
        for (const creation of creations) {
            const count = probes.length;
            createSkeletonPage(
                retry,
                creation.sectionBreakConfig,
                retry.skeletonResourceReference,
                creation.pageNumber,
                creation.breakType,
                creation.pageContext
            );
            if (probes.length !== count + 1 || probes[count].frame !== creation.frame) {
                same = false;
                break;
            }
        }
    } finally {
        retry.storyPageCreations = [];
    }
    if (!same) {
        if (minimumMargins != null && retry.headerFooterMinimumMargins != null) {
            retry.headerFooterMinimumMargins.clear();
            for (const [key, value] of minimumMargins) {
                retry.headerFooterMinimumMargins.set(key, value);
            }
        }
        return StoryRelayout.CHANGED;
    }

    // Every page keeps its body and shows the stories of the retry.
    creations.forEach((creation, index) => {
        const probe = probes[index].page;
        if (probe.headerLayoutKey !== undefined || creation.page.headerLayoutKey !== undefined) {
            creation.page.headerLayoutKey = probe.headerLayoutKey;
        }
        if (probe.footerLayoutKey !== undefined || creation.page.footerLayoutKey !== undefined) {
            creation.page.footerLayoutKey = probe.footerLayoutKey;
        }
    });
    const stories = retry.skeleton;
    for (const [target, source] of [[skeleton.skeHeaders, stories.skeHeaders], [skeleton.skeFooters, stories.skeFooters]] as const) {
        target.clear();
        for (const [segmentId, pages] of source) {
            target.set(segmentId, pages);
        }
    }
    // The drawing anchors of the stories, as their last layout left them (the body keeps its own).
    for (const [key, anchors] of stories.drawingAnchor ?? []) {
        skeleton.drawingAnchor?.set(key, anchors);
    }
    // As a full pass ends (DocumentSkeleton._createSkeleton): the inline drawings and borders of every story page.
    for (const pagesByKey of [...skeleton.skeHeaders.values(), ...skeleton.skeFooters.values()]) {
        for (const page of pagesByKey.values()) {
            updateInlineDrawingCoordsAndBorder(retry, [page]);
        }
    }
    retry.skeleton = skeleton;
    retry.skeletonResourceReference = {
        skeHeaders: skeleton.skeHeaders,
        skeFooters: skeleton.skeFooters,
        skeListLevel: skeleton.skeListLevel,
        drawingAnchor: skeleton.drawingAnchor,
    };
    retry.paginationMetrics = ctx.paginationMetrics;
    return StoryRelayout.REUSED;
}

/**
 * The stories of `pages`, pages of the pass before that a pass laid out again for its fields meets
 * (DocumentSkeleton._tryConvergeAtCleanStart), laid out as `ctx` lays them out: with its fields, and with numbers
 * shifted by `numberShift`. The pages take them when every page keeps its frame, as the body of the pass before needs
 * (StoryRelayout.REUSED); otherwise nothing changes and the result is false.
 */
export function layoutStoriesOfMetPages(
    ctx: ILayoutContext,
    previous: IDocumentSkeletonCached,
    pages: IDocumentSkeletonPage[],
    numberShift: number
): boolean {
    const storied = pages.filter((page) => page.headerId || page.footerId);
    if (storied.length === 0) {
        return true;
    }
    if (ctx.headerFooterReferenceResolver != null || (ctx.headerFooterReferenceBodies?.size ?? 0) > 0) {
        return false;
    }
    const stories = [[ctx.skeleton.skeHeaders, previous.skeHeaders, 'headerId', 'headerLayoutKey'], [ctx.skeleton.skeFooters, previous.skeFooters, 'footerId', 'footerLayoutKey']] as const;
    const creations = ctx.storyPageCreations;
    if (creations == null) {
        // Stories without fields of the pages: the same in every pass, laid out as the pass before laid them out.
        if (storied.some((page) => typeof page.headerLayoutKey === 'string' || typeof page.footerLayoutKey === 'string')) {
            return false;
        }
        for (const page of storied) {
            for (const [target, source, idKey, layoutKey] of stories) {
                const id = page[idKey];
                const key = page[layoutKey] ?? page.pageWidth;
                const story = id ? source.get(id)?.get(key) : undefined;
                if (!id || target.get(id)?.has(key)) {
                    continue;
                }
                if (story == null) {
                    return false;
                }
                const byKey = target.get(id) ?? new Map();
                byKey.set(key, story);
                target.set(id, byKey);
            }
        }
        return true;
    }
    if (storiesHaveLists(ctx)) {
        return false;
    }
    const recorded = storied.map((page) => getStoryPageCreation(page));
    if (recorded.some((creation) => creation == null)) {
        return false;
    }
    const known = stories.map(([target]) => new Map([...target].map(([id, byKey]) => [id, new Set(byKey.keys())])));
    const minimumMargins = ctx.headerFooterMinimumMargins == null ? null : new Map(ctx.headerFooterMinimumMargins);
    // the anchors of the drawings of the stories, which a story laid out adds its lines to
    const anchors = ctx.skeletonResourceReference.drawingAnchor;
    const storyAnchors = new Map([...anchors ?? []].filter(([segmentId]) => segmentId !== '').map(([segmentId, byParagraph]) =>
        [segmentId, new Map([...byParagraph].map(([index, anchor]) => [index, { ...anchor, elements: [...anchor.elements] }]))]));
    const probes: IStoryPageCreation[] = [];
    ctx.storyPageCreations = probes;
    let same = true;
    try {
        for (const creation of recorded as IStoryPageCreation[]) {
            const count = probes.length;
            createSkeletonPage(
                ctx,
                creation.sectionBreakConfig,
                ctx.skeletonResourceReference,
                creation.pageNumber + numberShift,
                creation.breakType,
                creation.pageContext
            );
            if (probes.length !== count + 1 || probes[count].frame !== creation.frame) {
                same = false;
                break;
            }
        }
    } finally {
        ctx.storyPageCreations = creations;
    }
    if (!same) {
        // the stories laid out for nothing go, and the margins they reserved
        stories.forEach(([target], index) => {
            for (const [id, byKey] of target) {
                const before = known[index].get(id);
                for (const key of [...byKey.keys()]) {
                    if (!before?.has(key)) {
                        byKey.delete(key);
                    }
                }
                if (byKey.size === 0 && before == null) {
                    target.delete(id);
                }
            }
        });
        if (minimumMargins != null && ctx.headerFooterMinimumMargins != null) {
            ctx.headerFooterMinimumMargins.clear();
            for (const [key, value] of minimumMargins) {
                ctx.headerFooterMinimumMargins.set(key, value);
            }
        }
        for (const segmentId of [...anchors?.keys() ?? []]) {
            if (segmentId !== '') {
                const kept = storyAnchors.get(segmentId);
                if (kept == null) {
                    anchors!.delete(segmentId);
                } else {
                    const target = anchors!.get(segmentId)!;
                    target.clear();
                    for (const [index, anchor] of kept) {
                        target.set(index, anchor);
                    }
                }
            }
        }
        return false;
    }
    storied.forEach((page, index) => {
        const probe = probes[index];
        if (probe.page.headerLayoutKey !== undefined || page.headerLayoutKey !== undefined) {
            page.headerLayoutKey = probe.page.headerLayoutKey;
        }
        if (probe.page.footerLayoutKey !== undefined || page.footerLayoutKey !== undefined) {
            page.footerLayoutKey = probe.page.footerLayoutKey;
        }
        // recorded with the number before the shift, which the meeting adds (_pushStoryPageCreations)
        setStoryPageCreation(page, { ...probe, page, pageNumber: recorded[index]!.pageNumber });
    });
    return true;
}
