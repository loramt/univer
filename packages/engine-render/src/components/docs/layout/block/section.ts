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

import type { Nullable } from '@univerjs/core';
import { DataStreamTreeNodeType, TableTextWrapType } from '@univerjs/core';
import type { IDocumentSkeletonPage } from '../../../../basics/i-document-skeleton-cached';
import type { ISectionBreakConfig } from '../../../../basics/interfaces';
import type { DataStreamTreeNode } from '../../view-model/data-stream-tree-node';
import type { DocumentViewModel } from '../../view-model/document-view-model';
import type { ILayoutContext } from '../tools';
import { DocumentSkeletonPageType } from '../../../../basics/i-document-skeleton-cached';
import { recordBodyBlockState } from '../layout-map';
import { createSkeletonPage, getNextSkeletonPageNumber } from '../model/page';
import { dealWithBlockError } from './block-error';
import { appendColumnGroupBlockLine, createColumnGroupSkeleton } from './column';
import { dealWidthParagraph } from './paragraph/paragraph-layout';

export interface IDealWithSectionOptions {
    startParagraphIndex?: number;
    maxParagraphs?: number;
}

export function dealWithSection(
    ctx: ILayoutContext,
    viewModel: DocumentViewModel,
    sectionNode: DataStreamTreeNode,
    curPage: IDocumentSkeletonPage,
    sectionBreakConfig: ISectionBreakConfig,
    layoutAnchor: Nullable<number>,
    options?: IDealWithSectionOptions
) {
    const allCurrentSkeletonPages: IDocumentSkeletonPage[] = [];
    const renderedBlockIdMap = new Map<string, boolean>();
    const outerSectionPages = ctx.sectionPages;
    if (curPage.type === DocumentSkeletonPageType.BODY && curPage.segmentId === '') {
        ctx.sectionPages = allCurrentSkeletonPages;
    }
    try {
        return _dealWithSectionBlocks(ctx, viewModel, sectionNode, curPage, sectionBreakConfig, layoutAnchor, allCurrentSkeletonPages, renderedBlockIdMap, options);
    } finally {
        ctx.sectionPages = outerSectionPages;
    }
}

function _dealWithSectionBlocks(
    ctx: ILayoutContext,
    viewModel: DocumentViewModel,
    sectionNode: DataStreamTreeNode,
    curPage: IDocumentSkeletonPage,
    sectionBreakConfig: ISectionBreakConfig,
    layoutAnchor: Nullable<number>,
    allCurrentSkeletonPages: IDocumentSkeletonPage[],
    renderedBlockIdMap: Map<string, boolean>,
    options?: IDealWithSectionOptions
) {
    let paragraphStartIndex = options?.startParagraphIndex ?? 0;

    if (layoutAnchor != null) {
        const { startIndex, endIndex } = sectionNode;
        if (layoutAnchor >= startIndex && layoutAnchor <= endIndex) {
            for (let pi = 0; pi < sectionNode.children.length; pi++) {
                const paragraph = sectionNode.children[pi];
                if (paragraph.endIndex === layoutAnchor) {
                    paragraphStartIndex = pi;
                    break;
                }
            }
        }
    }

    const paragraphEndIndex = Math.min(
        sectionNode.children.length,
        paragraphStartIndex + (options?.maxParagraphs ?? Number.POSITIVE_INFINITY)
    );

    for (let i = paragraphStartIndex; i < paragraphEndIndex; i++) {
        const paragraphNode = sectionNode.children[i];
        if (viewModel.getCollapsedHeadingAtOffset(paragraphNode.startIndex)) {
            continue;
        }
        if (ctx.bodyBlockStates != null && curPage.type === DocumentSkeletonPageType.BODY && curPage.segmentId === '' &&
            ctx.recordedBodyBlock !== paragraphNode.startIndex) {
            recordBodyBlockState(ctx, paragraphNode);
        }
        let skeletonPages: IDocumentSkeletonPage[] = [];
        let currentPageCache = curPage;
        if (allCurrentSkeletonPages.length > 0) {
            currentPageCache = allCurrentSkeletonPages[allCurrentSkeletonPages.length - 1];
        }

        if (paragraphNode.nodeType === DataStreamTreeNodeType.PARAGRAPH) {
            // Paragraph
            // Opening the anchor paragraph on a new page is a one-shot relayout instruction.
            // Keeping it would advance the paragraph by one more page on every dirty-layout retry.
            if (
                ctx.paragraphsOpenNewPage.delete(paragraphNode.endIndex) &&
                currentPageCache.sections.some((section) => section.columns.some((column) => column.lines.length > 0))
            ) {
                currentPageCache = createSkeletonPage(
                    ctx,
                    sectionBreakConfig,
                    ctx.skeletonResourceReference,
                    getNextSkeletonPageNumber(currentPageCache, sectionBreakConfig),
                    undefined,
                    currentPageCache
                );
            }
            skeletonPages = dealWidthParagraph(
                ctx,
                viewModel,
                paragraphNode,
                currentPageCache,
                sectionBreakConfig,
                sectionNode.children[i + 1]?.nodeType === DataStreamTreeNodeType.PARAGRAPH
                    ? sectionNode.children[i + 1]
                    : undefined
            );
        }

        if (paragraphNode.nodeType === DataStreamTreeNodeType.COLUMN_GROUP) {
            const columnGroupSkeleton = createColumnGroupSkeleton(
                ctx,
                currentPageCache,
                viewModel,
                paragraphNode,
                sectionBreakConfig
            );

            if (columnGroupSkeleton && appendColumnGroupBlockLine(currentPageCache, columnGroupSkeleton)) {
                skeletonPages = [currentPageCache];
            }
        }

        if (skeletonPages.length === 0) {
            skeletonPages = dealWithBlockError();
        }

        _pushPage(allCurrentSkeletonPages, skeletonPages);

        if (ctx.isDirty) {
            break;
        }
    }

    const { segmentId } = curPage;

    if (ctx.isDirty && ctx.layoutStartPointer[segmentId] != null) {
        // Rollback the skeleton to the layout start point.
        const anchor = ctx.layoutStartPointer[segmentId] as number;
        rollbackSectionPages(
            anchor,
            allCurrentSkeletonPages,
            sectionNode.children.find(({ endIndex }) => endIndex === anchor)?.startIndex
        );
    }

    return {
        pages: allCurrentSkeletonPages,
        renderedBlockIdMap,
        nextParagraphIndex: paragraphEndIndex,
        complete: paragraphEndIndex >= sectionNode.children.length,
    };
}

// Roll back pages to the state it was in before the dirty paragraph. The tables of the text flow of that paragraph and
// of the ones after it (from `paragraphStart`, the start of the dirty paragraph in the stream) leave the page where it
// starts, as their lines do: laid out again they come back, and left there they took the room of the lines laid out
// again before them (K12: the paragraph before a table whose last rows go with the paragraph after it, laid out again,
// went below the table it came before, to a new page). Floating tables stay, for the lines before them to go around.
export function rollbackSectionPages(
    paragraphIndex: number,
    allCurrentSkeletonPages: IDocumentSkeletonPage[],
    paragraphStart?: number
): void {
    let findFirstDirtyLine = false;
    for (let pageIndex = 0; pageIndex < allCurrentSkeletonPages.length; pageIndex++) {
        const page = allCurrentSkeletonPages[pageIndex];

        for (let sectionIndex = 0; sectionIndex < page.sections.length; sectionIndex++) {
            const section = page.sections[sectionIndex];

            for (let columnIndex = 0; columnIndex < section.columns.length; columnIndex++) {
                const column = section.columns[columnIndex];

                for (let lineIndex = 0; lineIndex < column.lines.length; lineIndex++) {
                    const line = column.lines[lineIndex];

                    if (line.paragraphIndex === paragraphIndex) {
                        findFirstDirtyLine = true;
                        column.lines.splice(lineIndex);
                        break;
                    }
                }

                if (findFirstDirtyLine) {
                    let columnSplitIndex = column.lines.length ? columnIndex + 1 : columnIndex;
                    columnSplitIndex = Math.max(columnSplitIndex, 1);
                    const preColumnIndex = columnSplitIndex - 1;
                    if (preColumnIndex >= 0) {
                        section.columns[preColumnIndex].isFull = false;
                    }
                    section.columns.splice(columnSplitIndex);
                    break;
                }
            }

            if (findFirstDirtyLine) {
                const sectionSplitIndex = sectionIndex + 1;
                page.sections.splice(sectionSplitIndex);
                break;
            }
        }

        if (findFirstDirtyLine) {
            if (paragraphStart != null) {
                for (const [id, table] of [...page.skeTables]) {
                    if (table.tableSource?.textWrap !== TableTextWrapType.WRAP && table.st >= paragraphStart) {
                        page.skeTables.delete(id);
                    }
                }
            }
            // Even if all the rows are removed, leave an empty page with an empty section and column.
            // This is because this keeps the image cache(skeDrawings) on the page.
            const pageSplitIndex = pageIndex + 1;
            allCurrentSkeletonPages.splice(Math.max(pageSplitIndex, 1));
            break;
        }
    }
}

function _pushPage(allCurrentSkeletonPages: IDocumentSkeletonPage[], blockSkeletonPages: IDocumentSkeletonPage[]) {
    const lastIndex = allCurrentSkeletonPages.length - 1;
    const lastOldPage = allCurrentSkeletonPages[lastIndex];
    const firstNewPage = blockSkeletonPages[0];

    if (lastOldPage === firstNewPage) {
        blockSkeletonPages.splice(0, 1);
    }

    allCurrentSkeletonPages.push(...blockSkeletonPages);
}
