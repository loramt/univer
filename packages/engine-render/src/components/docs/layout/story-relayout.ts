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
import type { ILayoutContext, IStoryPageCreation } from './tools';
import { createSkeletonPage } from './model/page';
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
