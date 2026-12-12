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

import type { ColumnSeparatorType, ICustomRange, IDocumentBody, IDocumentData, IDrawings, IParagraph, ISectionColumnProperties, ITable, LocaleService, Nullable } from '@univerjs/core';
import {
    BaselineOffset,
    BooleanNumber,
    CustomRangeType,
    DataStreamTreeNodeType,
    DataStreamTreeTokenType,
    DisposableCollection,
    DocumentDataModel,
    DocumentFlavor,
    PositionedObjectLayoutType,
    PRESET_LIST_TYPE,
    resolveDocumentParagraphStyle,
    SectionType,
    Skeleton,
    TableTextWrapType,
} from '@univerjs/core';
import { Subject } from 'rxjs';
import type {
    IDocumentSkeletonCached,
    IDocumentSkeletonColumn,
    IDocumentSkeletonColumnGroup,
    IDocumentSkeletonColumnGroupColumn,
    IDocumentSkeletonDivide,
    IDocumentSkeletonDrawing,
    IDocumentSkeletonDrawingAnchor,
    IDocumentSkeletonGlyph,
    IDocumentSkeletonLine,
    IDocumentSkeletonPage,
    IDocumentSkeletonRow,
    IDocumentSkeletonSection,
    IDocumentSkeletonTable,
    IParagraphList,
    ISkeletonResourceReference,
} from '../../../basics/i-document-skeleton-cached';
import type {
    IDocsConfig,
    INodeInfo,
    INodePosition,
    INodeSearch,
    ISectionBreakConfig,
} from '../../../basics/interfaces';
import type { IBoundRectNoAngle, IViewportInfo, Vector2 } from '../../../basics/vector2';
import type { IDocsCustomBlockRenderViewport } from '../custom-block-render-viewport';
import type { DataStreamTreeNode } from '../view-model/data-stream-tree-node';
import type { ISlicedTableSkeletonBuildState, ITableSkeletonBuildState } from './block/table';
import type { IDocumentSkeletonPagePatch } from './document-layout-page-patch';
import type {
    IDocumentLayoutBlockGeometryPublication,
    IDocumentLayoutDrawingAnchorPublication,
    IDocumentLayoutGeometryPublication,
    IDocumentLayoutPagePublication,
    IDocumentLayoutResourcePublication,
} from './document-layout-publication';
import type {
    DocumentLayoutMode,
    DocumentLayoutReason,
    IDocumentLayoutApplyResult,
    IDocumentLayoutInvalidation,
    IDocumentLayoutPageRange,
    IDocumentLayoutProgress,
    IDocumentLayoutProtectedPageRange,
    IDocumentLayoutProtectedRange,
} from './document-layout-types';
import type { IPageReference } from './header-footer-field';
import type { DocumentLayoutMapGeometry, DocumentLayoutMapLists, IDocumentLayoutMap, IDocumentLayoutMapPage, IDocumentLayoutMapStart, ITableRowStart } from './layout-map';
import type { IDocumentPaginationMetrics, IHeaderFooterFieldPageNumber, ILayoutContext } from './tools';
import {
    BreakType,
    DocumentSkeletonPageType,
    GlyphType,
    LineType,
    PageLayoutType,
} from '../../../basics/i-document-skeleton-cached';
import { getDocsCustomBlockRenderViewport } from '../custom-block-render-viewport';
import { getDocumentCompatibilityPolicy, isTraditionalDocumentCompatibility } from '../document-compatibility';
import { getDocumentReferenceLayoutResolver, hasDocumentReferenceLayout } from '../document-reference-layout';
import { getDocumentHeaderFooterReferenceResolver, getHeaderFooterReferencePageKey, hasDocumentHeaderFooterReferenceLayout, registerDocumentHeaderFooterReferenceResolver } from '../header-footer-reference';
import { Liquid } from '../liquid';
import { getDocsTableRenderViewport, hasDocsTableHorizontalViewport } from '../table-render-viewport';
import { createDocTextBoxData, getDocTextBox, getDocTextBoxContentSize } from '../text-box-content';
import { DocumentEditArea, DocumentViewModel } from '../view-model/document-view-model';
import { copyMovedLinesMark, hasMovedLines } from './block/paragraph/linebreaking';
import { getHyphenationLanguage } from './block/paragraph/shaping';
import { dealWithSection, rollbackSectionPages } from './block/section';
import {
    cachePrecomputedSlicedTableSkeletons,
    cachePrecomputedTableSkeleton,
    finishResumedTableSlicesPreview,
    getResumedTableFirstSlice,
    getTableIdAndSliceIndex,
    isFinishedTableRow,
    markFinishedTableRow,
    resolveTableForLayout,
    startTableSkeletonBuild,
    startTableSkeletonsBuild,
    startTableSkeletonsBuildFromRow,
    stepTableSkeletonBuild,
    stepTableSkeletonsBuild,
} from './block/table';
import {
    applyDocumentSkeletonContinuousBlock,
    hydrateDocumentSkeletonPage,
    hydrateDocumentSkeletonPageMaterializationPlaceholder,
    serializeDocumentSkeletonPage,
} from './document-layout-page-patch';
import { DocumentEndnoteLayout, getEndnoteFlowBottom } from './endnote-layout';
import { DocumentFootnoteLayout } from './footnote-layout';
import { formatFieldNumber, getBodyPageFieldKey, getPageReferenceBookmark } from './header-footer-field';
import { getHeaderFooterReferenceOffsetMap } from './header-footer-reference-projection';
import { Hyphen } from './hyphenation/hyphen';
import { Lang } from './hyphenation/lang';
import { LanguageDetector } from './hyphenation/language-detector';
import { createMapPlaceholderPage, DOCUMENT_LAYOUT_MAP_VERSION, getBlockFlowStart, getBodyBlockStates, getPageGeometry, matchesMapPage, recordBodyBlockState, recordBodyBlockStates, serializeListState } from './layout-map';
import { warnLayout } from './layout-warnings';
import { createSkeletonCellPages, createSkeletonPage, getNextSkeletonPageNumber, getStoryPageCreation, layoutCellParagraphAgain, setStoryPageCreation } from './model/page';
import { createSkeletonSection } from './model/section';
import { formatNoteNumber, resolveNoteReferences } from './note-numbering';
import { layoutPagelessDocumentNotes } from './pageless-note-layout';
import { projectDocumentReferenceLayout } from './reference-layout-projection';
import { FontCache } from './shaping-engine/font-cache';
import { layoutStoriesForFieldRetry, layoutStoriesOfMetPages, StoryRelayout } from './story-relayout';
import { adoptTextEchoCellGeometry, adoptTextEchoParagraphGeometry, compareTextEchoCell, compareTextEchoParagraph, findTextEchoCell, findTextEchoGlyph, listLabels, paragraphLines, replaceTextEchoParagraph, shiftTextEchoOffsets } from './text-echo';
import {
    getDrawingAnchorClearCount,
    getLastLine,
    getLastNotFullColumnInfo,
    getLastPage,
    getNullSkeleton,
    getPageFromPath,
    prepareSectionBreakConfig,
    resetContext,
    setDrawingAnchorClearCount,
    setPageParent,
    updateBlockIndex,
    updateInlineDrawingCoords,
    updateInlineDrawingCoordsAndBorder,
    updateParagraphBorders,
} from './tools';

const INTERACTION_PAGE_WINDOW_SIZE = 5;

function getEffectiveSectionType(sectionType: SectionType | undefined): SectionType {
    return sectionType == null || sectionType === SectionType.SECTION_TYPE_UNSPECIFIED
        ? SectionType.NEXT_PAGE
        : sectionType;
}

function getSectionPageNumberStart(ctx: ILayoutContext, sectionIndex: number, page: IDocumentSkeletonPage | undefined, config: ISectionBreakConfig): number {
    if (page == null) {
        return config.pageNumberStart ?? 1;
    }
    if (page.sectionId === config.sectionId) {
        return page.pageNumberStart;
    }
    // Several continuous sections can share a physical page. Inherit the last
    // restart on that page, including when reflow starts after that section.
    const sections = ctx.viewModel.getChildren();
    for (let index = sectionIndex; index >= 0; index--) {
        const section = ctx.viewModel.getSectionBreak(sections[index].endIndex);
        if (section?.sectionId === page.sectionId) {
            break;
        }
        if (section?.pageNumberStart != null) {
            return section.pageNumberStart;
        }
    }
    return page.pageNumber;
}

function hasCompatiblePageGeometry(page: IDocumentSkeletonPage, config: ReturnType<typeof prepareSectionBreakConfig>): boolean {
    const { pageSize, pageOrient, marginTop, marginBottom, marginLeft, marginRight } = config;
    return page.pageWidth === pageSize?.width &&
        page.pageHeight === pageSize?.height &&
        page.pageOrient === pageOrient &&
        page.originMarginTop === marginTop &&
        page.originMarginBottom === marginBottom &&
        page.marginLeft === marginLeft &&
        page.marginRight === marginRight;
}

function isSameLayoutMetric(left: number, right: number): boolean {
    return Math.abs(left - right) < 0.01;
}

function hasCompatiblePhysicalPage(page: IDocumentSkeletonPage, config: ReturnType<typeof prepareSectionBreakConfig>): boolean {
    const { pageSize, pageOrient } = config;
    return page.pageWidth === pageSize?.width &&
        page.pageHeight === pageSize?.height &&
        page.pageOrient === pageOrient;
}

function hasAvailableContinuousSectionSpace(page: IDocumentSkeletonPage): boolean {
    const lastSection = page.sections.at(-1);
    const contentHeight = page.pageHeight - page.marginTop - page.marginBottom;
    const flowHeight = Math.max(
        0,
        ...(lastSection?.columns ?? []).flatMap((column) =>
            column.lines.map((line) => line.top + line.lineHeight)
        )
    );
    return (lastSection?.top ?? 0) + flowHeight < contentHeight - 1e-6;
}

function hasOnlyExplicitPageBoundaryMarkers(page: IDocumentSkeletonPage): boolean {
    if ((page.skeTables?.size ?? 0) > 0) {
        return false;
    }
    return (page.sections ?? []).every((section) =>
        section.columns.every((column) =>
            column.lines.every((line) =>
                line.divides.every((divide) =>
                    divide.glyphGroup.every(({ raw, streamType }) =>
                        raw === DataStreamTreeTokenType.PARAGRAPH ||
                        streamType === DataStreamTreeTokenType.PARAGRAPH ||
                        raw === DataStreamTreeTokenType.PAGE_BREAK ||
                        streamType === DataStreamTreeTokenType.PAGE_BREAK ||
                        raw === DataStreamTreeTokenType.SECTION_BREAK ||
                        streamType === DataStreamTreeTokenType.SECTION_BREAK
                    )
                )
            )
        )
    );
}

interface IColumnFlowLine {
    line: IDocumentSkeletonLine;
    gapBefore: number;
}

function collectColumnFlowLines(columns: IDocumentSkeletonColumn[]): IColumnFlowLine[] {
    return columns.flatMap((column) => {
        let previousBottom = 0;
        return column.lines.map((line) => {
            const gapBefore = Math.max(0, line.top - previousBottom);
            previousBottom = line.top + line.lineHeight;
            return { line, gapBefore };
        });
    });
}

function takeBalancedColumnLineCount(
    flowLines: IColumnFlowLine[],
    startIndex: number,
    remainingColumnCount: number,
    targetHeight: number
): number {
    const maximumCount = flowLines.length - startIndex - (remainingColumnCount - 1);
    let count = 0;
    let height = 0;

    while (count < maximumCount) {
        const { line, gapBefore } = flowLines[startIndex + count];
        const nextHeight = height + gapBefore + line.lineHeight;
        if (count > 0 && Math.abs(targetHeight - height) <= Math.abs(targetHeight - nextHeight)) {
            break;
        }
        height = nextHeight;
        count++;
    }

    return Math.max(1, count);
}

function hasSameColumnGeometry(
    currentColumns: ISectionColumnProperties[],
    nextColumns: ISectionColumnProperties[]
): boolean {
    return currentColumns.length === nextColumns.length && currentColumns.every((column, index) => {
        const nextColumn = nextColumns[index];
        return nextColumn != null &&
            Math.abs(column.width - nextColumn.width) <= 0.01 &&
            Math.abs(column.paddingEnd - nextColumn.paddingEnd) <= 0.01;
    });
}

/**
 * Word balances the final page of a multi-column section before a continuous
 * section break. The normal page layout intentionally fills columns in flow
 * order, so rebalance the final line-only fragment once its complete height is
 * known. Tables, column groups, drawings, and unequal-width columns stay on
 * the regular layout path because moving those blocks requires a full relayout.
 */
function balanceFinalContinuousColumnSection(page: IDocumentSkeletonPage): void {
    const section = page.sections.at(-1);
    if (section == null || section.columns.length < 2 || section.columns.at(-1)?.isFull) {
        return;
    }
    const firstWidth = section.columns[0].width;
    if (
        section.columns.some((column) =>
            Math.abs(column.width - firstWidth) > 0.01 ||
            column.drawingLRIds.length > 0 ||
            column.lines.some((line) => line.type !== LineType.PARAGRAPH || line.tableId !== '')
        ) ||
        page.skeColumnGroups.size > 0 ||
        page.skeDrawings.size > 0
    ) {
        return;
    }

    const flowLines = collectColumnFlowLines(section.columns);
    if (flowLines.length < section.columns.length) {
        return;
    }

    let lineIndex = 0;
    let remainingHeight = flowLines.reduce(
        (height, { line, gapBefore }) => height + gapBefore + line.lineHeight,
        0
    );
    for (let columnIndex = 0; columnIndex < section.columns.length; columnIndex++) {
        const column = section.columns[columnIndex];
        const remainingColumnCount = section.columns.length - columnIndex;
        const lineCount = remainingColumnCount === 1
            ? flowLines.length - lineIndex
            : takeBalancedColumnLineCount(
                flowLines,
                lineIndex,
                remainingColumnCount,
                remainingHeight / remainingColumnCount
            );
        const assignedLines = flowLines.slice(lineIndex, lineIndex + lineCount);
        let columnHeight = 0;

        column.lines = assignedLines.map(({ line, gapBefore }) => {
            columnHeight += gapBefore;
            line.top = columnHeight;
            line.parent = column;
            columnHeight += line.lineHeight;
            return line;
        });
        column.height = columnHeight;
        column.isFull = false;
        remainingHeight -= assignedLines.reduce(
            (height, { line, gapBefore }) => height + gapBefore + line.lineHeight,
            0
        );
        lineIndex += lineCount;
    }

    section.height = Math.max(...section.columns.map((column) => column.height ?? 0));
}

function isTargetPageParity(pageNumber: number, sectionType: SectionType): boolean {
    return sectionType === SectionType.EVEN_PAGE ? pageNumber % 2 === 0 : pageNumber % 2 === 1;
}

export enum DocumentSkeletonState {
    PENDING = 'pending',
    CALCULATING = 'calculating',
    READY = 'ready',
    INVALID = 'invalid',
}

export interface IDocumentCustomBlockPresentationRefreshResult {
    didRefresh: boolean;
    requiresLayout: boolean;
}

interface IMapLayoutState {
    map: IDocumentLayoutMap;
    /** The page the layout started at, and the page it must reach. */
    startPageIndex: number;
    targetPageIndex: number;
    /** The block of the start, for a layout that would go back before it. */
    section: number;
    block: number;
    mismatch: string | null;
    publishedPlaceholders: boolean;
    /** The slices of the table a start between two rows begins in, laid out before the block (tableRow). */
    pendingRowBuild?: ISlicedTableSkeletonBuildState | null;
    /** The pages from the start up to this index are laid out and checked against the map. */
    verifiedEnd: number;
}

interface ICleanEditStart {
    pageIndex: number;
    section: number;
    block: number;
    /** The last page whose start the layout compared with the layout before (_tryConvergeAtCleanStart). */
    checkedPageIndex?: number;
    /** The last page under whose content a block was compared with the layout before (midPage). */
    checkedMidPageIndex?: number;
    /** The pages of the layout before up to which the layout let them go (_releasePassedPreviousPages). */
    releasedThrough?: number;
    /** The pages the layout of the edit laid out again before it met the layout before. */
    convergedAt?: { pageIndex: number; previousPageIndex: number };
    /** The slices of the table a start between two rows begins in, laid out before the block (tableRow). */
    pendingRowBuild: ISlicedTableSkeletonBuildState | null;
    /** The start keeps the lines of the page of the edit before the edited paragraph (_preparePaginatedParagraphPrefix). */
    pageTail?: boolean;
    /**
     * The table of the edit, which starts on the page of the start under the blocks before it: it is laid out from the
     * row of the edit, with the rows before it as the layout before finished them (_findEditRowStart).
     */
    tablePlan?: IEditTablePlan | null;
}

/** A table laid out from the row of an edit on its first page (ICleanEditStart.tablePlan). */
interface IEditTablePlan {
    tableStart: number;
    listTruncations?: Map<string, Map<number, IParagraphList[]>>;
    wholeRowsAhead?: boolean;
    tableRow: Omit<ITableRowStart, 'opening' | 'keptWithParagraph'>;
    sliceRows: IDocumentSkeletonRow[];
    lists: DocumentLayoutMapLists;
    /** What the layout before wrote down of the rows of the table, which the rows before the row of the edit keep. */
    rows: {
        starts?: Map<number, ITableRowStart>;
        lists?: Map<number, Map<string, IParagraphList[][]>>;
        measures?: Map<number, { height: number; pageBreak: boolean }>;
        rollbacks?: Set<number>;
    };
}

/** What a layout started from a map did (stepLayoutFromMap). */
export interface IDocumentLayoutMapProgress {
    generation: number;
    /** The pages up to the target are laid out, or the layout stopped on a mismatch. */
    done: boolean;
    /** Why the layout does not agree with the map: the caller drops the map and lays the document out normally. */
    mismatch: string | null;
    /** The pages laid out, from firstPageIndex to lastPageIndex; every other page is a placeholder of the map. */
    firstPageIndex: number;
    lastPageIndex: number;
    pageCount: number;
    didPublish: boolean;
    elapsedTime: number;
}

/** The fields the stories and the body of a complete layout showed (IDocumentLayoutMap.fields). */
interface ICompletedFieldState {
    pageCount?: number;
    storyPageNumbers?: Map<string, IHeaderFooterFieldPageNumber[]>;
    references?: Map<string, IPageReference>;
    cycle: boolean;
    resolver: boolean;
}

interface IIncrementalLayoutState {
    generation: number;
    reason: DocumentLayoutReason;
    mode: DocumentLayoutMode;
    publicationBaseSkeleton: Nullable<IDocumentSkeletonCached>;
    ctx: ILayoutContext;
    sectionIndex: number;
    paragraphIndex: number;
    sectionInitialized: boolean;
    sectionBreakConfig: Nullable<ISectionBreakConfig>;
    layoutAnchor: Nullable<number>;
    priorityAnchor: Nullable<number>;
    minimumPublicationHeight: number;
    priorityPageIndex: number;
    priorityPageEnd: Nullable<number>;
    interactionPageTail: Nullable<IInteractionPageTail>;
    interactionPageComplete: boolean;
    interactionWindowComplete: boolean;
    interactionWindowResume: Nullable<IInteractionWindowResume>;
    invalidation: Nullable<IDocumentLayoutInvalidation>;
    laidOutThrough: number;
    stableLaidOutThrough: number;
    complete: boolean;
    cancelled: boolean;
    processedBlockCount: number;
    totalBlockCount: number;
    startedAt: number;
    maxBlockDuration: number;
    pendingTableBuild: Nullable<ITableSkeletonBuildState>;
    pendingSlicedTableBuild: Nullable<ISlicedTableSkeletonBuildState>;
    pendingParagraphCheckpoint: Nullable<IIncrementalParagraphCheckpoint>;
    stablePageCount: number;
    finalizedPageCount: number;
    anchorPublished: boolean;
    lastPublishedPageCount: number;
    lastPublishedBlockCount: number;
    publicationRevision: number;
    paginationRevision: number;
    /** The pages shown when the layout started again for its page fields: its completion shows at least as many. */
    fieldRestartShownPageCount: number;
    reuseUnaffectedTail: boolean;
    allowMetadataOnlyStructuralTailReuse: boolean;
    reusedTail: boolean;
    tailConvergencePageCount: number;
    dirtyRetries: Map<number, number>;
    preparedHyphenationNodes: WeakSet<DataStreamTreeNode>;
    /**
     * The copies an isolated publication made of the pages of the active layout, with what the page looked like then:
     * a page that did not change since is published again with the same copy (_createPublishablePartialSkeleton).
     */
    publishedPageCopies: WeakMap<IDocumentSkeletonPage, { copy: IDocumentSkeletonPage; signature: string }>;
    /** The pages published before that the final publication changed (IDocumentLayoutProgress.revisedPageIndexes). */
    revisedPageIndexes?: number[];
    /** What each page showed when a shared publication first published it (getPageContentSignature). */
    publishedSignatures?: Map<number, { page: IDocumentSkeletonPage; signature: string }>;
    /** The context whose fields the stories of the final layout show, when it is not `ctx` (a body kept for them). */
    fieldContext?: ILayoutContext;
    /** A layout started from a layout map (startLayoutFromMap). */
    fromMap?: IMapLayoutState;
    /**
     * A layout of an edit that started at the clean start of a page of the layout before it (_prepareCleanEditStart):
     * the pages before are those of that layout.
     */
    cleanStart?: ICleanEditStart;
    /**
     * The page of the caret published before the table that holds it is laid out to its end
     * (_tryPublishTableCaretPage): the step that made it reports it as its publication.
     */
    tablePreviewPublished?: { publishedPageCount: number };
    /** The row the table build of the start had reached when the page of the caret was last looked for. */
    tablePreviewRow?: number;
    /**
     * The pass before of a layout laid out again for its fields, and the offsets of the body whose fields it may show
     * otherwise: the pass meets it after them, as a layout of an edit meets the layout before (_tryConvergeAtCleanStart).
     */
    fieldPassBase?: IDocumentSkeletonCached;
    fieldPassInvalidation?: IDocumentLayoutInvalidation;
    pendingHyphenation: Promise<void> | null;
    hyphenationError: Error | null;
    waitForHyphenationPatterns: boolean;
}

interface IInteractionPageTail {
    previousSkeleton: IDocumentSkeletonCached;
    previousPage: IDocumentSkeletonPage;
    anchorEnd: number;
    previousAnchorEnd: number;
    pageEnd: number;
    nextBlockIndex: number;
    nextSectionIndex: number;
    nextParagraphIndex: number;
    resumeBlockIndex: number;
    resumeSectionIndex: number;
    resumeParagraphIndex: number;
    terminal: boolean;
}

interface IInteractionWindowResume {
    anchorEnd: number;
    pageEnd: number;
    processedBlockCount: number;
    sectionIndex: number;
    paragraphIndex: number;
}

interface IIncrementalParagraphCheckpoint {
    pageIndex: number;
    /** How many times a layout had cleared the anchors of the drawings when the checkpoint was taken. */
    drawingAnchorClears: number;
    page: IDocumentSkeletonPage;
    /** The page the checkpoint copied: the pages that show a story record it, and the copy replaces it. */
    source: IDocumentSkeletonPage;
    /** How many pages that show a story the pass had recorded (story-relayout.ts). */
    storyPageCreationCount: number | undefined;
    /** The counters of the lists when the paragraph deferred its table (getListLevelSignature). */
    listsAtDefer?: string;
    skeHeaders: IDocumentSkeletonCached['skeHeaders'];
    skeFooters: IDocumentSkeletonCached['skeFooters'];
    skeListLevel: NonNullable<ISkeletonResourceReference['skeListLevel']>;
    drawingAnchor: NonNullable<ISkeletonResourceReference['drawingAnchor']>;
    layoutStartPointer: ILayoutContext['layoutStartPointer'];
    isDirty: boolean;
    floatObjectsCache: ILayoutContext['floatObjectsCache'];
    paragraphConfigCache: ILayoutContext['paragraphConfigCache'];
    sectionBreakConfigCache: ILayoutContext['sectionBreakConfigCache'];
    paragraphsOpenNewPage: ILayoutContext['paragraphsOpenNewPage'];
    paginationMetrics: ILayoutContext['paginationMetrics'];
}

interface ITopLevelBlockEntry {
    block: DataStreamTreeNode;
    sectionIndex: number;
    paragraphIndex: number;
}

function getLayoutNow(): number {
    return typeof performance === 'undefined' ? Date.now() : performance.now();
}

function mapCurrentOffsetToPrevious(
    offset: number,
    invalidation: IDocumentLayoutInvalidation | undefined
): number {
    if (invalidation == null || offset < invalidation.oldStart) {
        return offset;
    }
    if (offset < invalidation.newEnd) {
        return invalidation.oldStart;
    }
    return offset - (invalidation.newEnd - invalidation.oldEnd);
}

function mapPreviousOffsetToCurrent(
    offset: number,
    invalidation: IDocumentLayoutInvalidation | undefined
): number {
    if (invalidation == null || offset < invalidation.oldStart) {
        return offset;
    }
    if (offset < invalidation.oldEnd) {
        return invalidation.newEnd;
    }
    return offset + (invalidation.newEnd - invalidation.oldEnd);
}

function cloneLineFlowForPublish(
    source: IDocumentSkeletonLine,
    parent?: IDocumentSkeletonColumn
): IDocumentSkeletonLine {
    const line: IDocumentSkeletonLine = {
        ...source,
        divides: [],
        parent,
    };
    if (source.bullet != null) {
        line.bullet = { ...source.bullet };
    }
    // A retained or published line must own its full parent graph. Sharing
    // divides leaves hit-tested glyphs pointing at a page in the old skeleton.
    line.divides = source.divides.map((sourceDivide): IDocumentSkeletonDivide => {
        const divide: IDocumentSkeletonDivide = {
            ...sourceDivide,
            glyphGroup: [],
            parent: line,
        };
        divide.glyphGroup = sourceDivide.glyphGroup.map((glyph) => ({
            ...glyph,
            parent: divide,
        }));
        return divide;
    });
    return line;
}

function getCompletedFieldState(ctx: ILayoutContext): ICompletedFieldState {
    return {
        pageCount: ctx.fieldPageCount,
        storyPageNumbers: ctx.headerFooterFieldPageNumbers,
        references: ctx.fieldReferencePages,
        cycle: ctx.fieldCountCycle === true,
        resolver: ctx.headerFooterReferenceResolver != null,
    };
}

/** The counters of the lists, as the paragraphs they count: one comparable value. */
function getListLevelSignature(lists: Nullable<Map<string, IParagraphList[][]>>): string {
    return JSON.stringify([...(lists ?? [])].map(([key, levels]) => [key, Array.from(levels, (level) => (level ?? []).map((item) => item.paragraph.startIndex))]));
}

/**
 * A pass whose story fields may change records the pages that show a story: the next pass can then lay out only the
 * stories again (story-relayout.ts).
 */
function recordStoryPageCreations(ctx: ILayoutContext): void {
    ctx.storyPageCreations = ctx.hasPageCountDependentFields && ctx.headerFooterReferenceResolver == null
        ? []
        : undefined;
}

/**
 * What a page shows, as one comparable value: every field of plain value (number, string, boolean) of the page and of
 * everything drawn on it, its sections, columns, lines, divides and glyphs, its tables, rows and cells, its drawings,
 * notes and note decorations, and the objects of plain data of its lines (borders, paragraph borders, bullet). A page published before the end of the
 * layout whose value changes since is published again (IDocumentLayoutProgress.revisedPageIndexes).
 */
function getPageContentSignature(page: IDocumentSkeletonPage): string {
    let a = 0x811C9DC5;
    let b = 0x01000193;
    const mix = (text: string) => {
        for (let index = 0; index < text.length; index++) {
            const code = text.charCodeAt(index);
            a = Math.imul(a ^ code, 0x01000193);
            b = Math.imul(b ^ code, 0x5BD1E995) + (b << 5);
        }
    };
    const plain = (node: object | null | undefined) => {
        if (node == null) {
            mix('~');
            return;
        }
        for (const key in node) {
            const value = (node as Record<string, unknown>)[key];
            const type = typeof value;
            if (type === 'number' || type === 'string' || type === 'boolean') {
                mix(key);
                mix(String(value));
            }
        }
        mix('|');
    };
    // A line's objects of plain data too: its borders, the borders of its paragraph, its bullet.
    const lineObjects = (line: IDocumentSkeletonLine) => {
        for (const key in line) {
            const value = (line as unknown as Record<string, unknown>)[key];
            if (value != null && typeof value === 'object' && key !== 'parent' && key !== 'divides') {
                mix(key);
                mix(JSON.stringify(value, (inner, item) => (inner === 'parent' ? undefined : item)));
            }
        }
    };
    const flow = (flowPage: IDocumentSkeletonPage) => {
        plain(flowPage);
        for (const section of flowPage.sections) {
            plain(section);
            for (const column of section.columns) {
                plain(column);
                for (const line of column.lines) {
                    plain(line);
                    lineObjects(line);
                    for (const divide of line.divides) {
                        plain(divide);
                        for (const glyph of divide.glyphGroup) {
                            plain(glyph);
                        }
                    }
                }
            }
        }
        for (const [id, drawing] of flowPage.skeDrawings) {
            mix(id);
            plain(drawing);
        }
        for (const [id, table] of flowPage.skeTables) {
            mix(id);
            plain(table);
            for (const row of table.rows) {
                plain(row);
                for (const cell of row.cells) {
                    if (cell != null) {
                        flow(cell);
                    }
                }
            }
        }
        for (const note of [...(flowPage.notes ?? []), ...(flowPage.noteDecorations ?? [])]) {
            plain(note);
            if (note.page != null) {
                flow(note.page);
            }
        }
    };
    flow(page);
    return `${(a >>> 0).toString(16)}${(b >>> 0).toString(16)}`;
}

/**
 * What a publication shows of a page of the active layout, as one comparable value: its offsets, margins, notes, the
 * places of its drawings and tables, and the place and offsets of each of its lines.
 */
/**
 * The page whose lines the borders of the paragraphs of page `index` join (updateParagraphBorders): the page before it,
 * or, over pages that hold no line of the body, as those of a table that fills them, the last page before them that holds
 * one. The paragraph after such a table forms one box with the paragraph before it when their borders are the same.
 */
function getParagraphBorderNeighbourIndex(pages: IDocumentSkeletonPage[], index: number): number {
    let neighbour = index - 1;
    while (neighbour > 0 && !pages[neighbour].sections.some((section) => section.columns.some((column) => column.lines.length > 0))) {
        neighbour--;
    }
    return neighbour;
}

/** Whether the lines of the body of two copies of a page have the same borders. */
function hasSameLineBorders(first: IDocumentSkeletonPage, second: IDocumentSkeletonPage): boolean {
    const lines = (page: IDocumentSkeletonPage) => page.sections.flatMap((section) => section.columns.flatMap((column) => column.lines));
    const firstLines = lines(first);
    const secondLines = lines(second);
    return firstLines.length === secondLines.length && firstLines.every((line, index) => {
        const other = secondLines[index];
        const borders = (value: typeof line) => JSON.stringify([value.borderTop, value.borderBottom, value.borderBetween, value.borderLeft, value.borderRight]);
        return borders(line) === borders(other);
    });
}

function getPublishedPageSignature(page: IDocumentSkeletonPage): string {
    const parts: unknown[] = [
        page.st,
        page.ed,
        page.pageNumber,
        page.marginTop,
        page.marginBottom,
        page.footnoteHeight,
        page.notes?.length,
        page.headerLayoutKey,
        page.footerLayoutKey,
    ];
    for (const [id, drawing] of page.skeDrawings) {
        parts.push(id, drawing.aLeft, drawing.aTop, drawing.width, drawing.height);
    }
    for (const [id, table] of page.skeTables) {
        parts.push(id, table.top, table.left, table.height, table.rows.length);
    }
    for (const section of page.sections) {
        parts.push(section.top, section.height, section.st, section.ed);
        for (const column of section.columns) {
            parts.push(column.lines.length, column.st, column.ed);
            for (const line of column.lines) {
                parts.push(line.top, line.lineHeight, line.st, line.ed, line.divides.length);
            }
        }
    }
    return JSON.stringify(parts);
}

function clonePageFlowForPublish(source: IDocumentSkeletonPage): IDocumentSkeletonPage {
    const page: IDocumentSkeletonPage = {
        ...source,
        sections: [],
        // Continuous-page merging translates drawing coordinates. Keep partial
        // publications isolated from the active layout graph so publishing the
        // same page fragment again cannot accumulate that translation.
        skeDrawings: new Map([...source.skeDrawings].map(([drawingId, drawing]) => [
            drawingId,
            { ...drawing },
        ])),
        skeTables: new Map([...source.skeTables].map(([tableId, table]) => [
            tableId,
            { ...table },
        ])),
        skeColumnGroups: new Map([...source.skeColumnGroups].map(([groupId, group]) => [
            groupId,
            { ...group },
        ])),
        parent: undefined,
    };

    const cloneFlowNodes = (sourcePage: IDocumentSkeletonPage, targetPage: IDocumentSkeletonPage) => {
        targetPage.sections = sourcePage.sections.map((sourceSection) => {
            const section: IDocumentSkeletonSection = {
                ...sourceSection,
                columns: [],
                parent: targetPage,
            };
            section.columns = sourceSection.columns.map((sourceColumn) => {
                const column: IDocumentSkeletonColumn = {
                    ...sourceColumn,
                    lines: [],
                    parent: section,
                };
                column.lines = sourceColumn.lines.map((sourceLine) => cloneLineFlowForPublish(sourceLine, column));
                return column;
            });
            return section;
        });
    };

    cloneFlowNodes(source, page);

    const cloneEmbeddedStructures = (sourcePage: IDocumentSkeletonPage, targetPage: IDocumentSkeletonPage) => {
        targetPage.skeTables = new Map([...sourcePage.skeTables].map(([tableId, sourceTable]) => {
            const table: IDocumentSkeletonTable = {
                ...sourceTable,
                rows: [],
                parent: targetPage,
            };
            table.rows = sourceTable.rows.map((sourceRow) => {
                const row: IDocumentSkeletonRow = {
                    ...sourceRow,
                    cells: [],
                    parent: table,
                };
                row.cells = sourceRow.cells.map((sourceCell) => {
                    const cell = {
                        ...sourceCell,
                        sections: [],
                        parent: row,
                    };
                    cloneFlowNodes(sourceCell, cell);
                    cloneEmbeddedStructures(sourceCell, cell);
                    return cell;
                });
                return row;
            });
            return [tableId, table];
        }));
        targetPage.skeColumnGroups = new Map([...sourcePage.skeColumnGroups].map(([groupId, sourceGroup]) => {
            const group: IDocumentSkeletonColumnGroup = {
                ...sourceGroup,
                columns: [],
                parent: targetPage,
            };
            group.columns = sourceGroup.columns.map((sourceColumn) => {
                const columnPage: IDocumentSkeletonPage = {
                    ...sourceColumn.page,
                    sections: [],
                };
                const column: IDocumentSkeletonColumnGroupColumn = {
                    ...sourceColumn,
                    parent: group,
                    page: columnPage,
                };
                columnPage.parent = column;
                cloneFlowNodes(sourceColumn.page, column.page);
                cloneEmbeddedStructures(sourceColumn.page, column.page);
                return column;
            });
            return [groupId, group];
        }));
    };

    cloneEmbeddedStructures(source, page);

    copyPageNotes(source, page);

    return page;
}

/**
 * The notes and their decorations of a copy of a page, with their pages copied too: shared, they kept the page they
 * were copied from as their parent, and through it that layout's whole skeleton, one for every edit published (on the
 * Mosaico, which has a note on most pages, about 11 MB more after each edit, never released).
 */
function copyPageNotes(source: IDocumentSkeletonPage, page: IDocumentSkeletonPage): void {
    if (source.notes != null) {
        page.notes = source.notes.map((sourceNote) => {
            const note = { ...sourceNote, parent: page };
            note.page = clonePageFlowForPublish(sourceNote.page);
            note.page.parent = note;
            return note;
        });
    }
    if (source.noteDecorations != null) {
        page.noteDecorations = source.noteDecorations.map((sourceDecoration) => {
            const decoration = { ...sourceDecoration };
            if (sourceDecoration.page != null) {
                decoration.page = clonePageFlowForPublish(sourceDecoration.page);
            }
            return decoration;
        });
    }
}

function copyPageBoundaryMetadata(
    target: IDocumentSkeletonPage,
    source: IDocumentSkeletonPage
): void {
    target.breakType = source.breakType;
    if (source.isExplicitPageBreak == null) {
        delete target.isExplicitPageBreak;
    } else {
        target.isExplicitPageBreak = source.isExplicitPageBreak;
    }
    if (source.isNaturalPageOverflow == null) {
        delete target.isNaturalPageOverflow;
    } else {
        target.isNaturalPageOverflow = source.isNaturalPageOverflow;
    }
}

/** The offsets of a page moved by `delta` characters, as a layout of the text shifted by an edit gives them. */
export function shiftPageCharacterOffsets(page: IDocumentSkeletonPage, delta: number): void {
    for (const note of page.notes ?? []) {
        note.referenceIndex += delta;
    }
    if (delta === 0) {
        return;
    }
    const shiftRange = (value: { st: number; ed: number }) => {
        value.st += delta;
        value.ed += delta;
    };
    const shiftFlow = (flowPage: IDocumentSkeletonPage) => {
        shiftRange(flowPage);
        for (const section of flowPage.sections) {
            shiftRange(section);
            for (const column of section.columns) {
                shiftRange(column);
                for (const line of column.lines) {
                    shiftRange(line);
                    line.paragraphIndex += delta;
                    if (line.bullet != null) {
                        line.bullet.startIndexItem += delta;
                    }
                    for (const divide of line.divides) {
                        // a divide without glyphs keeps the range it was created with (updateBlockIndex)
                        if (divide.glyphGroup.length > 0) {
                            shiftRange(divide);
                        }
                    }
                }
            }
        }
    };
    const shiftEmbeddedStructures = (flowPage: IDocumentSkeletonPage) => {
        for (const table of flowPage.skeTables.values()) {
            shiftRange(table);
            for (const row of table.rows) {
                shiftRange(row);
                for (const cell of row.cells) {
                    // Empty cells use the zero range as a sentinel. Populated cells
                    // retain body-absolute ranges and therefore follow the edit delta.
                    if (cell.st !== 0 || cell.ed !== 0) {
                        shiftFlow(cell);
                        shiftEmbeddedStructures(cell);
                    }
                }
            }
        }
        for (const group of flowPage.skeColumnGroups.values()) {
            shiftRange(group);
            for (const column of group.columns) {
                shiftRange(column);
                if (column.page.st !== 0 || column.page.ed !== 0) {
                    shiftFlow(column.page);
                    shiftEmbeddedStructures(column.page);
                }
            }
        }
    };

    shiftFlow(page);
    shiftEmbeddedStructures(page);
}

/** Whether two values of a layout are the same, field by field, but for the links to their parents. */
function isSameLayoutValue(left: unknown, right: unknown): boolean {
    if (left === right) {
        return true;
    }
    if (typeof left === 'number' && typeof right === 'number') {
        return Number.isNaN(left) && Number.isNaN(right);
    }
    if (left == null || right == null || typeof left !== 'object' || typeof right !== 'object' || Array.isArray(left) !== Array.isArray(right)) {
        return false;
    }
    if (left instanceof Map || right instanceof Map) {
        if (!(left instanceof Map) || !(right instanceof Map) || left.size !== right.size) {
            return false;
        }
        for (const [key, value] of left) {
            if (!right.has(key) || !isSameLayoutValue(value, right.get(key))) {
                return false;
            }
        }
        return true;
    }
    const leftKeys = Object.keys(left).filter((key) => key !== 'parent' && (left as Record<string, unknown>)[key] !== undefined);
    const rightKeys = Object.keys(right).filter((key) => key !== 'parent' && (right as Record<string, unknown>)[key] !== undefined);
    if (leftKeys.length !== rightKeys.length) {
        return false;
    }
    return leftKeys.every((key) => isSameLayoutValue((left as Record<string, unknown>)[key], (right as Record<string, unknown>)[key]));
}

/**
 * Whether a page being laid out holds what a page of the layout before holds before the block at `oldBlockStart`, its
 * offsets shifted by `delta`: the same lines and the same tables, both pages of one section and one column, without
 * drawings and without notes of that content. The block and those after it are then laid out on it as on the page of the
 * layout before. `pageStart` is the end of the page before the page being laid out, from which its offsets are counted.
 */
function hasSamePagePrefix(page: IDocumentSkeletonPage, pageStart: number, old: IDocumentSkeletonPage, delta: number, oldBlockStart: number): boolean {
    const single = (target: IDocumentSkeletonPage) => target.sections.length === 1 && target.sections[0].columns.length === 1;
    if (!single(page) || !single(old) || page.skeDrawings.size > 0 || old.skeDrawings.size > 0 ||
        page.skeColumnGroups.size > 0 || old.skeColumnGroups.size > 0 ||
        (page.notes?.length ?? 0) > 0 || (page.noteDecorations?.length ?? 0) > 0 ||
        (old.notes ?? []).some((note) => note.referenceIndex < oldBlockStart)) {
        return false;
    }
    const laid = clonePageFlowForPublish(page);
    updateBlockIndex([laid], pageStart);
    const before = clonePageFlowForShift(old);
    shiftPageCharacterOffsets(before, delta);
    const lines = laid.sections[0].columns[0].lines;
    const oldLines = before.sections[0].columns[0].lines;
    if (lines.length === 0 || oldLines.length < lines.length || oldLines[lines.length - 1].paragraphIndex >= oldBlockStart + delta) {
        return false;
    }
    // the borders of a paragraph join those of the paragraph before it when they are the same (updateParagraphBorders):
    // a block with borders, or under a line with borders, is not met there, as a page that begins with one is not
    if (oldLines[lines.length - 1].paragraphBorders != null || oldLines[lines.length]?.paragraphBorders != null) {
        return false;
    }
    if (!lines.every((line, index) => isSameLayoutValue(line, oldLines[index]))) {
        return false;
    }
    for (const [id, table] of laid.skeTables) {
        if (!isSameLayoutValue(table, before.skeTables.get(id))) {
            return false;
        }
    }
    return [...before.skeTables.values()].every((table) => laid.skeTables.has(table.tableId) || table.st >= oldBlockStart + delta);
}

/** A character the echo of a key lays out like any other: not a mark of the structure of the document. */
function isEchoCharacter(char: string | undefined): boolean {
    return char != null && char.length > 0 && !/[\r\n\t\v\f\0\b\x1A-\x1F]/.test(char);
}

const releasedPages = new WeakSet<IDocumentSkeletonPage>();

/** Whether a page is the placeholder of a page a layout let go (releasePage). */
function isReleasedPage(page: IDocumentSkeletonPage): boolean {
    return releasedPages.has(page);
}

/**
 * The placeholder of a page of a layout the layout Worker lets go: its size, number and offsets, without its lines,
 * tables, drawings and notes.
 */
function releasePage(source: IDocumentSkeletonPage): IDocumentSkeletonPage {
    const page: IDocumentSkeletonPage = {
        ...source,
        isLayoutPlaceholder: true,
        sections: [],
        skeDrawings: new Map(),
        skeTables: new Map(),
        skeColumnGroups: new Map(),
        notes: undefined,
        noteDecorations: undefined,
        parent: undefined,
    };
    releasedPages.add(page);
    return page;
}

/** @internal */
export function clonePageLayoutPlaceholderForPublish(source: IDocumentSkeletonPage): IDocumentSkeletonPage {
    return {
        ...source,
        isLayoutPlaceholder: true,
        sections: [],
        st: -1,
        ed: -1,
        skeDrawings: new Map(),
        skeTables: new Map(),
        skeColumnGroups: new Map(),
        // a placeholder draws no notes; the source's kept the layout of the source alive (copyPageNotes)
        notes: undefined,
        noteDecorations: undefined,
        parent: undefined,
    };
}

/**
 * A copy of a page whose offsets will be shifted by an edit: it has its own notes, so that shifting their references
 * does not shift those of the page it copies (each publication of the page shifted them again).
 */
function clonePageFlowForShift(source: IDocumentSkeletonPage): IDocumentSkeletonPage {
    // its notes are its own (clonePageFlowForPublish), so shifting their references leaves the page it copies alone
    return clonePageFlowForPublish(source);
}

function clonePageLayoutPreviewForPublish(
    source: IDocumentSkeletonPage,
    mutationDelta: number
): IDocumentSkeletonPage {
    const preview = clonePageFlowForShift(source);
    preview.isLayoutPlaceholder = true;
    shiftPageCharacterOffsets(preview, mutationDelta);
    return preview;
}

/** @internal */
export function clonePageMaterializationPlaceholderForPublish(source: IDocumentSkeletonPage): IDocumentSkeletonPage {
    const placeholder = clonePageLayoutPlaceholderForPublish(source);
    delete placeholder.isLayoutPlaceholder;
    placeholder.isMaterializationPlaceholder = true;
    placeholder.st = source.st;
    placeholder.ed = source.ed;
    return placeholder;
}

function hasSamePageExitGeometry(
    previous: IDocumentSkeletonPage,
    current: IDocumentSkeletonPage
): boolean {
    const scalarKeys = [
        'sectionId',
        'pageWidth',
        'pageHeight',
        'pageOrient',
        'marginLeft',
        'marginRight',
        'marginTop',
        'marginBottom',
        'pageNumber',
        'pageNumberStart',
        'pageNumberFormat',
    ] as const;
    if (scalarKeys.some((key) => previous[key] !== current[key])) {
        return false;
    }

    return true;
}

function hasReusablePageDrawings(
    previous: IDocumentSkeletonPage,
    current: IDocumentSkeletonPage,
    invalidation: IDocumentLayoutInvalidation
): boolean {
    if (previous.skeDrawings.size === 0 && current.skeDrawings.size === 0) {
        return true;
    }
    // Offset-preserving styling must not invalidate hundreds of image-rich pages.
    // Keep offset-changing edits and wrapping floats on the existing layout path:
    // their continuation state is not captured by a page-boundary checkpoint.
    if (
        invalidation.oldEnd !== invalidation.newEnd ||
        previous.st !== current.st ||
        previous.skeDrawings.size !== current.skeDrawings.size
    ) {
        return false;
    }
    const geometryKeys = [
        'aLeft',
        'aTop',
        'width',
        'height',
        'angle',
        'columnLeft',
        'isPageBreak',
        'lineTop',
        'lineHeight',
        'blockAnchorTop',
    ] as const;
    for (const [drawingId, drawing] of previous.skeDrawings) {
        const next = current.skeDrawings.get(drawingId);
        const layoutType = drawing.drawingOrigin.layoutType;
        if (
            next == null ||
            (layoutType !== PositionedObjectLayoutType.INLINE && layoutType !== PositionedObjectLayoutType.WRAP_NONE) ||
            next.drawingOrigin.layoutType !== layoutType ||
            geometryKeys.some((key) => drawing[key] !== next[key])
        ) {
            return false;
        }
    }
    return true;
}

function hasReusablePaginatedTailBoundary(
    previousPage: IDocumentSkeletonPage,
    currentPage: IDocumentSkeletonPage,
    invalidation: IDocumentLayoutInvalidation,
    allowMetadataOnlyStructuralTailReuse: boolean
): boolean {
    if (previousPage.notes?.length || currentPage.notes?.length) {
        return false;
    }
    const mutationDelta = invalidation.newEnd - invalidation.oldEnd;
    const hasStructuralContainers = previousPage.skeTables.size > 0 ||
        previousPage.skeColumnGroups.size > 0 ||
        currentPage.skeTables.size > 0 ||
        currentPage.skeColumnGroups.size > 0;

    return invalidation.oldEnd <= previousPage.ed &&
        (!hasStructuralContainers || (
            allowMetadataOnlyStructuralTailReuse &&
            mutationDelta === 0 &&
            previousPage.st === currentPage.st
        )) &&
        hasReusablePageDrawings(previousPage, currentPage, invalidation) &&
        hasSamePageExitGeometry(previousPage, currentPage) &&
        invalidation.newEnd <= currentPage.ed &&
        currentPage.ed === previousPage.ed + mutationDelta;
}

function removeDupPages(ctx: ILayoutContext) {
    const hash = new Set();

    ctx.skeleton.pages = ctx.skeleton.pages.filter((page) => {
        const hasPage = hash.has(page);
        hash.add(page);

        return !hasPage;
    });
}

function mergeContinuousDuplicatePages(pages: IDocumentSkeletonPage[], mergeAll = false) {
    for (let index = 1; index < pages.length;) {
        const previousPage = pages[index - 1];
        const page = pages[index];

        if (!mergeAll && (previousPage.pageNumber !== page.pageNumber || previousPage.sectionId !== page.sectionId)) {
            index++;
            continue;
        }

        const topOffset = previousPage.height;

        for (const section of page.sections) {
            section.top += topOffset;
            section.parent = previousPage;
            previousPage.sections.push(section);
        }

        page.skeDrawings?.forEach((drawing, drawingId) => {
            drawing.aTop += topOffset;
            previousPage.skeDrawings.set(drawingId, drawing);
        });

        page.skeTables?.forEach((table, tableId) => {
            table.top += topOffset;
            table.parent = previousPage;
            previousPage.skeTables.set(tableId, table);
        });

        page.skeColumnGroups?.forEach((columnGroup, columnGroupId) => {
            columnGroup.top += topOffset;
            columnGroup.parent = previousPage;
            previousPage.skeColumnGroups.set(columnGroupId, columnGroup);
        });

        previousPage.height += page.height;
        previousPage.width = Math.max(previousPage.width, page.width);
        previousPage.ed = Math.max(previousPage.ed, page.ed);
        pages.splice(index, 1);
    }
}

interface IDistance {
    coordInPage: boolean;
    distance: number;
    nestLevel: number;
}

interface INearestCache {
    nearestNodeList: INodeInfo[];
    nearestNodeDistanceList: IDistance[];
}

export interface IFindNodeRestrictions {
    strict: boolean;
    segmentId: string;
    segmentPage: number;
}

function getPagePath(page: IDocumentSkeletonPage) {
    const path: (string | number)[] = [];
    let segmentId = page.segmentId;

    let skeNode: any = page;
    let parent: any = skeNode.parent;
    while (parent) {
        segmentId = parent.segmentId || segmentId;
        if (parent.page === skeNode && parent.noteId && parent.parent?.notes) {
            const index = parent.parent.notes.indexOf(parent);
            if (index !== -1) {
                path.unshift('notes', index, 'page');
            }
            skeNode = parent.parent;
            parent = skeNode.parent;
            continue;
        }
        if (parent.page === skeNode && parent.parent?.columns) {
            const index = parent.parent.columns.indexOf(parent);

            if (index !== -1) {
                path.unshift('columns', index, 'page');
            }

            skeNode = parent.parent;
            parent = skeNode?.parent;
            continue;
        }

        if (parent.pages) {
            const index = parent.pages.indexOf(skeNode);

            if (index !== -1) {
                path.unshift('pages', index);
            }
        } else if (parent.cells) {
            const index = parent.cells.indexOf(skeNode);

            if (index !== -1) {
                path.unshift('cells', index);
            }
        } else if (parent.rows) {
            const index = parent.rows.indexOf(skeNode);

            if (index !== -1) {
                path.unshift('rows', index);
            }
        } else if (parent.skeTables && parent.skeTables.has(skeNode.tableId)) {
            path.unshift('skeTables', skeNode.tableId);
        } else if (parent.skeColumnGroups && parent.skeColumnGroups.has(skeNode.columnGroupId)) {
            path.unshift('skeColumnGroups', skeNode.columnGroupId);
        }

        skeNode = parent;
        parent = parent?.parent;
    }

    return { path, segmentId };
}

function getBoundaryGlyphInPage(page: IDocumentSkeletonPage, useLast: boolean) {
    const sections = useLast ? [...page.sections].reverse() : page.sections;

    for (const section of sections) {
        const columns = useLast ? [...section.columns].reverse() : section.columns;
        for (const column of columns) {
            const lines = useLast ? [...column.lines].reverse() : column.lines;
            for (const line of lines) {
                const divides = useLast ? [...line.divides].reverse() : line.divides;
                for (const divide of divides) {
                    const glyphGroup = useLast ? [...divide.glyphGroup].reverse() : divide.glyphGroup;
                    const glyph = glyphGroup.find((item) => item.content?.length);

                    if (glyph) {
                        return {
                            section,
                            column,
                            line,
                            divide,
                            glyph,
                        };
                    }
                }
            }
        }
    }
}

function isHitTestAddressableGlyph(glyph: IDocumentSkeletonGlyph): boolean {
    return Boolean(glyph.content?.length) ||
        (glyph.streamType === DataStreamTreeTokenType.PARAGRAPH && glyph.count > 0);
}

function resolveUnclippedColumnHitBounds(column: IDocumentSkeletonColumnGroupColumn) {
    const bounds = { left: 0, top: 0, right: column.width, bottom: column.height };
    const page = column.page;
    for (const section of page.sections) {
        for (const nestedColumn of section.columns) {
            for (const line of nestedColumn.lines) {
                if (line.type === LineType.BLOCK) {
                    continue;
                }
                const top = page.marginTop + section.top + line.top;
                bounds.top = Math.min(bounds.top, top);
                bounds.bottom = Math.max(bounds.bottom, top + line.lineHeight);
                for (const divide of line.divides) {
                    const left = page.marginLeft + nestedColumn.left + (divide.left ?? 0) + (divide.paddingLeft ?? 0);
                    for (const glyph of divide.glyphGroup) {
                        if (!isHitTestAddressableGlyph(glyph)) {
                            continue;
                        }
                        bounds.left = Math.min(bounds.left, left + glyph.left);
                        bounds.right = Math.max(bounds.right, left + glyph.left + glyph.width);
                    }
                }
            }
        }
    }
    return bounds;
}

function getFirstBodyFlowCharIndex(page: IDocumentSkeletonPage): number {
    for (const section of page.sections) {
        for (const column of section.columns) {
            for (const line of column.lines) {
                for (const divide of line.divides) {
                    let charIndex = divide.st;
                    for (const glyph of divide.glyphGroup) {
                        if (isHitTestAddressableGlyph(glyph)) {
                            return charIndex;
                        }
                        charIndex += glyph.count;
                    }
                }
            }
        }
    }

    // A pure table-continuation page has no top-level body glyph. Its aggregate
    // start remains the correct signal that the spanning table must be rebuilt.
    return page.st;
}

function getLastBodyFlowCharIndex(page: IDocumentSkeletonPage): number {
    for (const section of [...page.sections].reverse()) {
        for (const column of [...section.columns].reverse()) {
            for (const line of [...column.lines].reverse()) {
                for (const divide of [...line.divides].reverse()) {
                    let charIndex = divide.st;
                    let lastAddressableIndex: number | null = null;
                    for (const glyph of divide.glyphGroup) {
                        if (isHitTestAddressableGlyph(glyph)) {
                            lastAddressableIndex = charIndex + Math.max(1, glyph.count) - 1;
                        }
                        charIndex += glyph.count;
                    }
                    if (lastAddressableIndex != null) {
                        return lastAddressableIndex;
                    }
                }
            }
        }
    }

    return page.ed;
}

function serializePaginatedContinuationCheckpoint(page: IDocumentSkeletonPagePatch): string {
    return JSON.stringify({
        st: page.st,
        ed: page.ed,
        sectionId: page.sectionId,
        headerId: page.headerId,
        footerId: page.footerId,
        headerLayoutKey: page.headerLayoutKey,
        footerLayoutKey: page.footerLayoutKey,
        pageWidth: page.pageWidth,
        pageHeight: page.pageHeight,
        pageOrient: page.pageOrient,
        marginLeft: page.marginLeft,
        marginRight: page.marginRight,
        marginTop: page.marginTop,
        marginBottom: page.marginBottom,
        pageNumber: page.pageNumber,
        pageNumberStart: page.pageNumberStart,
        pageNumberFormat: page.pageNumberFormat,
        breakType: page.breakType,
        segmentId: page.segmentId,
        type: page.type,
        // Main owns the complete protected-page geometry. Internal line wraps do
        // not participate in the merge checkpoint because Worker pages after the
        // protected range are complete, self-contained page publications. The
        // checkpoint only needs to prove that the next page starts at the same
        // logical offset and with the same paginated section configuration.
        notes: page.notes?.map((note) => ({
            noteId: note.noteId,
            referenceIndex: note.referenceIndex,
            continued: note.continued,
            page: serializePaginatedContinuationCheckpoint(note.page),
        })),
        tables: page.skeTables.map(([tableId, table]) => ({
            tableId,
            st: table.st,
            ed: table.ed,
            rows: table.rows.map((row) => ({
                index: row.index,
                st: row.st,
                ed: row.ed,
                isRepeatRow: row.isRepeatRow,
                cells: row.cells.map((cell) => ({ st: cell.st, ed: cell.ed })),
            })),
        })),
        columnGroups: page.skeColumnGroups.map(([columnGroupId, group]) => ({
            columnGroupId,
            st: group.st,
            ed: group.ed,
            columns: group.columns.map((column) => ({
                columnId: column.columnId,
                st: column.st,
                ed: column.ed,
                pageSt: column.page.st,
                pageEd: column.page.ed,
            })),
        })),
    });
}

function resolveMostSpecificPageByCharIndex(page: IDocumentSkeletonPage, charIndex: number): IDocumentSkeletonPage {
    for (const table of page.skeTables?.values() ?? []) {
        for (const row of table.rows) {
            for (const cell of row.cells) {
                if (cell.isMergedCellCovered) {
                    continue;
                }

                const { st, ed } = cell;

                if (charIndex >= st && charIndex <= ed) {
                    return resolveMostSpecificPageByCharIndex(cell, charIndex);
                }
            }
        }
    }

    for (const columnGroup of page.skeColumnGroups?.values() ?? []) {
        for (const column of columnGroup.columns) {
            const { st, ed } = column;

            if (charIndex >= st && charIndex <= ed) {
                return resolveMostSpecificPageByCharIndex(column.page, charIndex);
            }
        }
    }

    return page;
}

function hasRenderedNodeAtCharIndex(page: IDocumentSkeletonPage, charIndex: number): boolean {
    const specificPage = resolveMostSpecificPageByCharIndex(page, charIndex);

    for (const section of specificPage.sections) {
        for (const column of section.columns) {
            for (const line of column.lines) {
                for (const divide of line.divides) {
                    if (charIndex >= divide.st && charIndex <= divide.ed) {
                        return true;
                    }
                }
            }
        }
    }

    return false;
}

function hydrateDrawingAnchors(
    publication: IDocumentLayoutDrawingAnchorPublication
): Map<string, Map<number, IDocumentSkeletonDrawingAnchor>> {
    return new Map(publication.map(([segmentId, anchors]) => [
        segmentId,
        new Map(anchors.map(([paragraphIndex, anchor]) => [
            paragraphIndex,
            {
                ...anchor,
                // Line objects are active-layout scratch references. They are rebuilt
                // by createAndUpdateBlockAnchor when the next layout starts and must
                // not force a full-document scan on the presentation thread.
                elements: [],
            },
        ])),
    ]));
}

function getSegmentPageFromRelativePath(
    skeletonData: IDocumentSkeletonCached,
    segmentPageIndex: number,
    path: (string | number)[],
    segmentId?: string
): Nullable<IDocumentSkeletonPage> {
    const rootPage = skeletonData.pages[segmentPageIndex];
    if (rootPage == null) {
        return null;
    }

    const { headerId, footerId, pageWidth } = rootPage;
    const segmentPages = [
        headerId == null || (segmentId != null && segmentId !== headerId) ? null : skeletonData.skeHeaders.get(headerId)?.get(rootPage.headerLayoutKey ?? pageWidth),
        footerId == null || (segmentId != null && segmentId !== footerId) ? null : skeletonData.skeFooters.get(footerId)?.get(rootPage.footerLayoutKey ?? pageWidth),
    ];

    for (const segmentPage of segmentPages) {
        if (segmentPage == null) {
            continue;
        }

        const page = getPageFromPath({
            ...skeletonData,
            pages: [segmentPage],
        }, ['pages', 0, ...path]);

        if (page != null) {
            return page;
        }
    }

    return null;
}

/**
 * How many layouts the pages of the PAGEREF fields of a body may take to settle: a field that shows a page moves the
 * text after it, and the page of a bookmark can move with it. They settle in two layouts, rarely three.
 */
const MAX_PAGE_REFERENCE_PASSES = 6;

/** The size of the content of each text box measured so far, by its body and the frame it is laid out in. */
const textBoxContentSizes = new WeakMap<object, Map<string, { width: number; height: number }>>();

/**
 * The drawings of a Word document with the text boxes that fit their text (bodyPr spAutoFit) at the size Word gives
 * them: the height of their content with the insets, and with lines that do not wrap the width of the longest line
 * with the insets, smaller or larger than the size the file saved (the bench's probe caselle-adatta: A1, A2 and A3
 * grow from 23.6, 15.7 and 23.6 pt to their 11, 6 and 1 lines, A3 also from 78.7 to 251 pt wide; FT1 of the
 * verifier's probe v3-caselle-testata and D10 of v3-caselle-stili). Univer kept the saved size, and the text that
 * did not fit was lost. The other drawings stay as they are; the content is laid out once for a body and a frame.
 */
function fitTextBoxes(drawings: IDrawings | undefined, host: IDocumentData, localeService: LocaleService): IDrawings | undefined {
    let fitted: IDrawings | null = null;
    for (const [drawingId, drawing] of Object.entries(drawings ?? {})) {
        const textBox = getDocTextBox(drawing);
        const size = drawing?.docTransform?.size;
        if (!textBox?.autoFit || textBox.flow || !(size?.width && size.width > 0)) {
            continue;
        }
        const key = JSON.stringify([host.id, size.width, textBox.insets ?? {}, textBox.wrap !== false]);
        let sizes = textBoxContentSizes.get(textBox.body);
        let content = sizes?.get(key);
        if (content == null) {
            const dataModel = new DocumentDataModel(createDocTextBoxData(textBox, size.width, host, drawingId));
            const viewModel = new DocumentViewModel(dataModel);
            const skeleton = DocumentSkeleton.create(viewModel, localeService);
            try {
                skeleton.calculate();
                content = getDocTextBoxContentSize(skeleton.getSkeletonData()?.pages[0]);
            } catch (error) {
                console.warn(`The text box ${drawingId} could not be fitted to its text.`, error);
                continue;
            } finally {
                skeleton.dispose();
                viewModel.dispose();
                dataModel.dispose();
            }
            if (!sizes) {
                sizes = new Map();
                textBoxContentSizes.set(textBox.body, sizes);
            }
            sizes.set(key, content);
        }
        const insets = textBox.insets ?? {};
        const width = textBox.wrap === false ? content.width + (insets.left ?? 0) + (insets.right ?? 0) : size.width;
        const height = content.height + (insets.top ?? 0) + (insets.bottom ?? 0);
        if (Math.abs(width - size.width) < 0.001 && Math.abs(height - (size.height ?? 0)) < 0.001) {
            continue;
        }
        fitted ??= { ...drawings };
        fitted[drawingId] = { ...drawing, docTransform: { ...drawing.docTransform, size: { ...size, width, height } } };
    }
    return fitted ?? drawings;
}

export class DocumentSkeleton extends Skeleton {
    private _referenceLayoutSnapshot?: IDocumentData;
    private _calculatedDataModel?: DocumentDataModel;
    private _calculatedMutationRevision?: number;
    private _dirty$ = new Subject<boolean>();
    readonly dirty$ = this._dirty$.asObservable();

    private _layoutProgress$ = new Subject<IDocumentLayoutProgress>();
    readonly layoutProgress$ = this._layoutProgress$.asObservable();
    /**
     * Every progress of an external layout the page receives, also of a step that published nothing (an edit the
     * executor lays out while the pages shown stay): how far the layout is, for an indicator. Nothing reacts to it to
     * draw or lay out; layoutProgress$ stays the progress of what was published.
     */
    private _layoutStepProgress$ = new Subject<IDocumentLayoutProgress>();
    readonly layoutStepProgress$ = this._layoutStepProgress$.asObservable();

    /** Tells layoutStepProgress$ how far an external layout is (DocRenderController, for each step it receives). */
    reportLayoutStepProgress(progress: IDocumentLayoutProgress): void {
        this._layoutStepProgress$.next(progress);
    }

    private readonly _layoutPageMaterialized$ = new Subject<void>();
    readonly layoutPageMaterialized$ = this._layoutPageMaterialized$.asObservable();

    private _skeletonData: Nullable<IDocumentSkeletonCached>;

    private _findLiquid: Liquid = new Liquid();

    // Use for hyphenation.
    private _hyphen = Hyphen.getInstance();

    private _languageDetector = LanguageDetector.getInstance();

    private _initialWidth = 0;

    private _paginationMetrics: Nullable<IDocumentPaginationMetrics> = null;

    private _completedPageCount: number | undefined;
    /** The pages of the bookmarks of the PAGEREF fields in the last complete layout, where the next one starts from. */
    private _completedReferencePages: Map<string, IPageReference> | undefined;

    private _completedFieldState: ICompletedFieldState | undefined;

    /**
     * The layout from a layout map (startLayoutFromMap): the map, the pages it laid out and checked, the stories they
     * show, and the layout that goes on from its start (null once it can no longer go on).
     */
    private _mapLayout: {
        map: IDocumentLayoutMap;
        laid: Map<number, IDocumentSkeletonPage>;
        skeHeaders: IDocumentSkeletonCached['skeHeaders'];
        skeFooters: IDocumentSkeletonCached['skeFooters'];
        run: IIncrementalLayoutState | null;
        /** A generation whose pages are all laid out already: its step only publishes them. */
        readyGeneration: number | null;
        readyTarget: number;
    } | null = null;

    /**
     * A map of the pages the first layout here shows the rest of the document with (setLayoutMapExtent): its partial
     * publications end with a placeholder at its exact size for every page of the map after theirs, until an external
     * executor takes over or the layout is complete.
     */
    private _mapExtent: IDocumentLayoutMap | null = null;

    private _lastCompleteSkeletonData: Nullable<IDocumentSkeletonCached> = null;
    private _completedHeadingCollapseSignature = '[]';
    private _publishedHeadingCollapseSignature = '[]';

    private _pendingInvalidationAnchor: Nullable<number> = null;

    private _layoutGeneration = 0;

    private _activeLayout: Nullable<IIncrementalLayoutState> = null;

    private _externalLayoutProgress: Nullable<IDocumentLayoutProgress> = null;

    private _externalProtectedPages: Nullable<{
        range: IDocumentLayoutProtectedPageRange;
        pages: Map<number, {
            page: IDocumentSkeletonPage;
            checkpoint: string;
            /** The whole page as an executor publishes it, to tell a page whose text changed in the same geometry. */
            content: string;
        }>;
        divergenceStartPageIndex: number | null;
        pendingPages: Map<number, IDocumentSkeletonPage>;
        publishedPageIndexes: Set<number>;
    }> = null;

    private _externalProtectedContinuousLayout: Nullable<{
        range: Extract<IDocumentLayoutProtectedRange, { mode: 'continuous' }>;
        pendingPublications: IDocumentLayoutBlockGeometryPublication[];
    }> = null;

    private _topLevelBlockSections: DataStreamTreeNode[] | null = null;

    private _topLevelBlocks: ITopLevelBlockEntry[] = [];

    private readonly _isolateIncrementalPublications: boolean;

    private _modernPageWidth: number | undefined;

    private _modernHorizontalMargin: number | undefined;

    private readonly _lineGap: number;

    constructor(
        private _docViewModel: DocumentViewModel,
        localeService: LocaleService,
        options: { isolateIncrementalPublications?: boolean; lineGap?: number } = {}
    ) {
        super(localeService);
        this._isolateIncrementalPublications = options.isolateIncrementalPublications !== false;
        this._lineGap = options.lineGap ?? 0;
    }

    static create(
        docViewModel: DocumentViewModel,
        localeService: LocaleService,
        options?: { isolateIncrementalPublications?: boolean; lineGap?: number }
    ) {
        return new DocumentSkeleton(docViewModel, localeService, options);
    }

    override dispose(): void {
        this.cancelIncrementalLayout();
        super.dispose();
        this._layoutProgress$.complete();
        this._layoutStepProgress$.complete();
        this._layoutPageMaterialized$.complete();
        this._skeletonData = null;
        this._referenceLayoutSnapshot = undefined;
        this._lastCompleteSkeletonData = null;
        this._mapLayout = null;
        this._completedPageCount = undefined;
        this._completedReferencePages = undefined;
        this._pendingInvalidationAnchor = null;
        this._externalLayoutProgress = null;
        this._externalProtectedPages = null;
        this._externalProtectedContinuousLayout = null;
        this._topLevelBlockSections = null;
        this._topLevelBlocks = [];
        this._docViewModel.dispose();
        this._initialWidth = 0;
    }

    getViewModel() {
        return this._docViewModel;
    }

    /** The locale service of the skeleton, for the documents laid out inside it (text boxes). */
    getLocaleService(): LocaleService {
        return this._localeService;
    }

    /**
     * Layout the document.
     * PS: This method has significant impact on performance.
     */
    calculate(bounds?: IViewportInfo) {
        const dataModel = this.getViewModel().getDataModel();
        const mutationRevision = dataModel.getMutationRevision();
        if (!this.dirty && this._calculatedDataModel === dataModel && this._calculatedMutationRevision === mutationRevision) {
            return;
        }

        this.cancelIncrementalLayout();
        this._mapLayout = null;
        this._externalLayoutProgress = null;
        this._externalProtectedPages = null;
        this._externalProtectedContinuousLayout = null;
        let ctx = this._prepareLayoutContext();
        // A whole layout is the layout of a document laid out for the first time: the fields of a layout before it
        // (its page count, the pages of its bookmarks) would show the body other glyphs than a first layout shows.
        ctx.fieldPageCount = undefined;
        ctx.fieldReferencePages = undefined;
        recordStoryPageCreations(ctx);
        let skeleton = this._createSkeleton(ctx, bounds);
        while (true) {
            this._skeletonData = skeleton;
            let retry = this._prepareFieldCountRetry(ctx);
            if (retry == null) {
                break;
            }
            // When the stories take the same room and keep their drawings on every page, the body of this pass is the
            // body of the next one: only the stories are laid out again.
            const stories = layoutStoriesForFieldRetry(ctx, retry);
            if (stories === StoryRelayout.REUSED) {
                skeleton = retry.skeleton;
            } else {
                if (stories === StoryRelayout.CHANGED) {
                    retry = this._prepareFieldCountRetry(ctx)!;
                }
                recordStoryPageCreations(retry);
                skeleton = this._createSkeleton(retry, bounds);
            }
            ctx = retry;
        }
        if (this._skeletonData) {
            this._skeletonData = this._projectReferenceLayout(this._skeletonData);
        }
        this._lastCompleteSkeletonData = this._skeletonData;
        this._recordCompletedDataModel();
        this._completedHeadingCollapseSignature = this._getHeadingCollapseSignature();
        this._publishedHeadingCollapseSignature = this._completedHeadingCollapseSignature;
        this._completedPageCount = this._skeletonData?.pages.length;
        this._completedReferencePages = ctx.fieldReferencePages;
        this._completedFieldState = getCompletedFieldState(ctx);
        this._pendingInvalidationAnchor = null;
        this._paginationMetrics = ctx.paginationMetrics ?? null;
        this._calculatedDataModel = dataModel;
        this._calculatedMutationRevision = mutationRevision;
        this.makeDirty(false);
        this._dirty$.next(true);
    }

    /** The renderer may read transient field resources without changing the editable model. */
    getLayoutSnapshot(): IDocumentData {
        return this._referenceLayoutSnapshot ?? this.getViewModel().getSnapshot();
    }

    private _projectReferenceLayout(skeleton: IDocumentSkeletonCached): IDocumentSkeletonCached {
        this._referenceLayoutSnapshot = undefined;
        const source = this.getViewModel();
        const model = source.getDataModel();
        const resolver = hasDocumentReferenceLayout(model) ? getDocumentReferenceLayoutResolver(model) : undefined;
        if (!resolver) {
            return skeleton;
        }
        const original = source.getSnapshot();
        const headerFooterResolver = getDocumentHeaderFooterReferenceResolver(model);
        const projection = projectDocumentReferenceLayout(original, skeleton, resolver, (document) => {
            const projectedModel = new DocumentDataModel(document);
            const view = new DocumentViewModel(projectedModel);
            const interceptions = new DisposableCollection();
            const inheritInterceptors = (originalView: DocumentViewModel, projectedView: DocumentViewModel): void => {
                const originalBody = originalView.getBody();
                const projectedBody = projectedView.getBody();
                const offsets = originalBody && projectedBody && getHeaderFooterReferenceOffsetMap(originalBody, projectedBody);
                if (!offsets) {
                    return;
                }
                interceptions.add(projectedView.registerCustomRangeInterceptor({
                    getCustomRange: (index) => {
                        const range = projectedView.getCustomRangeRaw(index);
                        const inherited = originalView.getCustomRange(offsets[index]);
                        return range && inherited?.rangeId === range.rangeId ? { ...inherited, ...range } : range;
                    },
                    getCustomDecoration: (index) => {
                        const decoration = projectedView.getCustomDecorationRaw(index);
                        const inherited = originalView.getCustomDecoration(offsets[index]);
                        return decoration ? { ...inherited, ...decoration } : decoration;
                    },
                }));
            };
            inheritInterceptors(source, view);
            const sourceStories = [source.getHeaderFooterTreeMap().headerTreeMap, source.getHeaderFooterTreeMap().footerTreeMap, source.getNoteTreeMap()];
            const projectedStories = [view.getHeaderFooterTreeMap().headerTreeMap, view.getHeaderFooterTreeMap().footerTreeMap, view.getNoteTreeMap()];
            for (let index = 0; index < projectedStories.length; index++) {
                for (const [segmentId, projectedView] of projectedStories[index]) {
                    const originalView = sourceStories[index].get(segmentId);
                    if (originalView) {
                        inheritInterceptors(originalView, projectedView);
                    }
                }
            }
            const registration = headerFooterResolver && registerDocumentHeaderFooterReferenceResolver(projectedModel, headerFooterResolver);
            const projectedSkeleton = DocumentSkeleton.create(view, this._localeService, { lineGap: this._lineGap });
            try {
                projectedSkeleton.calculate();
                return projectedSkeleton.getSkeletonData()!;
            } finally {
                registration?.dispose();
                interceptions.dispose();
                projectedSkeleton.dispose();
                projectedModel.dispose();
            }
        });
        this._referenceLayoutSnapshot = projection?.document;
        return projection?.skeleton ?? skeleton;
    }

    private _getHeadingCollapseSignature(): string {
        return JSON.stringify(this.getViewModel().getHeadingSections()
            .filter((heading) => heading.collapsed)
            .map((heading) => [heading.paragraphId, heading.startOffset, heading.endOffset]));
    }

    startIncrementalLayout(options?: {
        reason?: DocumentLayoutReason;
        anchor?: number;
        priorityAnchor?: number;
        invalidation?: IDocumentLayoutInvalidation;
        modernPageWidth?: number;
        modernHorizontalMargin?: number;
        bounds?: IViewportInfo;
        /** Keep the current Modern viewport until a visibility change fills its replacement. */
        minimumPublicationHeight?: number;
        reuseUnaffectedTail?: boolean;
        /** The caller proved this edit only changes offset-preserving render metadata. */
        allowMetadataOnlyStructuralTailReuse?: boolean;
        preserveInteractionWindow?: boolean;
        /** Cooperative schedulers wait for code-split dictionaries before publishing. */
        waitForHyphenationPatterns?: boolean;
    }): number {
        // A fold changes the visibility of the suffix even when the heading's own geometry is unchanged.
        const headingCollapseSignature = this._getHeadingCollapseSignature();
        const headingVisibilityChanged = headingCollapseSignature !== this._completedHeadingCollapseSignature ||
            headingCollapseSignature !== this._publishedHeadingCollapseSignature;
        const layoutOptions = headingVisibilityChanged
            ? { ...options, anchor: 0, priorityAnchor: options?.priorityAnchor ?? options?.anchor ?? 0, invalidation: undefined, reuseUnaffectedTail: false, preserveInteractionWindow: false }
            : options;
        this._modernPageWidth = layoutOptions?.modernPageWidth;
        this._modernHorizontalMargin = layoutOptions?.modernHorizontalMargin;
        this.cancelIncrementalLayout();
        this._mapLayout = null;
        this._externalLayoutProgress = null;
        this._externalProtectedPages = null;
        this._externalProtectedContinuousLayout = null;

        const generation = ++this._layoutGeneration;
        const reason = layoutOptions?.reason ?? (layoutOptions?.anchor == null ? 'initial' : 'edit');
        const dataModel = this.getViewModel().getDataModel();
        const sections = this.getViewModel().getChildren();
        const topLevelBlocks = this._getTopLevelBlocks(sections);
        const mode: DocumentLayoutMode = dataModel.documentStyle.documentFlavor === DocumentFlavor.MODERN
            ? 'continuous'
            : 'paginated';
        const priorityAnchor = layoutOptions?.priorityAnchor ?? layoutOptions?.anchor;
        const hasPublishedCheckpoint = this._skeletonData != null || this._lastCompleteSkeletonData != null;
        const previousSkeleton = this._lastCompleteSkeletonData ?? this._skeletonData;
        const invalidation = layoutOptions?.invalidation;
        const layoutAnchor = layoutOptions?.anchor;
        const invalidationAnchor = layoutAnchor == null
            ? this._pendingInvalidationAnchor ?? undefined
            : Math.min(layoutAnchor, this._pendingInvalidationAnchor ?? layoutAnchor);
        // A cancelled typing generation leaves the last complete skeleton in the
        // coordinate space that existed before the first uncommitted edit. Map the
        // replacement physical page from that stable dirty anchor, not from the
        // latest logical caret, which may already have crossed the stale page end.
        const mutationDelta = invalidation == null ? 0 : invalidation.newEnd - invalidation.oldEnd;
        let priorityPageAnchor = priorityAnchor;
        if (priorityPageAnchor != null && invalidation != null) {
            if (priorityPageAnchor >= invalidation.newEnd) {
                priorityPageAnchor -= mutationDelta;
            } else if (priorityPageAnchor >= invalidation.oldStart) {
                priorityPageAnchor = invalidation.oldStart;
            }
        }
        priorityPageAnchor ??= invalidationAnchor;
        const priorityPageIndex = priorityPageAnchor == null || previousSkeleton == null
            ? -1
            : this._findBodyPageIndex(previousSkeleton.pages, priorityPageAnchor);
        const previousPriorityPage = priorityPageIndex < 0
            ? null
            : previousSkeleton?.pages[priorityPageIndex] ?? null;
        const previousPriorityPageEnd = previousPriorityPage == null
            ? null
            : getLastBodyFlowCharIndex(previousPriorityPage);
        const priorityPageEnd = previousPriorityPageEnd == null
            ? null
            : previousPriorityPageEnd + (
                invalidation != null && invalidation.oldStart <= previousPriorityPageEnd
                    ? mutationDelta
                    : 0
            );
        // An edit of a paginated document starts at the clean start of the page before it, as calculate() would lay
        // that page out: the layout map's data of that start (_prepareCleanEditStart).
        let cleanStart = mode === 'paginated' && invalidation != null && layoutOptions?.allowMetadataOnlyStructuralTailReuse !== true
            ? this._prepareCleanEditStart(invalidation)
            : null;
        let incrementalStart = cleanStart?.incrementalStart;
        if (cleanStart != null) {
            // The page of the edit keeps its lines before the edited paragraph and, when that paragraph keeps its
            // geometry, those after it (_tryReuseInteractionPageTail): that start is the clean start's when the
            // page holds lines that a layout from its start would give, none moved across its boundaries.
            const previous = this._lastCompleteSkeletonData!;
            const pageStart = this._prepareIncrementalLayoutStart(
                invalidationAnchor,
                mode,
                invalidation,
                layoutOptions?.preserveInteractionWindow === true,
                layoutOptions?.reuseUnaffectedTail === false
            );
            const pageIndex = pageStart.ctx.skeleton.pages.length - 1;
            if (
                pageStart.interactionPageTail != null &&
                pageIndex >= cleanStart.start.pageIndex &&
                pageStart.ctx.skeleton.pages.slice(0, pageIndex).every((page, index) => page === previous.pages[index]) &&
                !hasMovedLines(previous.pages[pageIndex]) &&
                (pageIndex === 0 || !hasMovedLines(previous.pages[pageIndex - 1])) &&
                !(previous.pages[pageIndex].notes?.length) &&
                !(previous.pages[pageIndex].noteDecorations?.length)
            ) {
                this._prepareEditFields(pageStart.ctx, previous.pages.slice(0, pageIndex));
                this._copyBodyBlockStates(previous, pageStart.ctx, pageStart.laidOutThrough + 1);
                incrementalStart = pageStart;
                cleanStart = {
                    ...cleanStart,
                    sectionBreakConfig: null as unknown as ISectionBreakConfig,
                    start: { pageIndex, section: pageStart.sectionIndex, block: pageStart.paragraphIndex, pendingRowBuild: null, pageTail: true },
                };
            }
        }
        if (incrementalStart == null) {
            incrementalStart = this._prepareIncrementalLayoutStart(
                invalidationAnchor,
                mode,
                invalidation,
                layoutOptions?.preserveInteractionWindow === true,
                layoutOptions?.reuseUnaffectedTail === false
            );
            if (mode === 'paginated') {
                // Every layout settles its fields as calculate() does, from a first layout's.
                const previous = this._lastCompleteSkeletonData;
                const kept = new Set(previous?.pages ?? []);
                this._prepareEditFields(incrementalStart.ctx, incrementalStart.ctx.skeleton.pages.filter((page) => kept.has(page)));
                if (previous != null && incrementalStart.laidOutThrough >= 0) {
                    // the blocks before its start keep the states the layout before wrote down for them
                    this._copyBodyBlockStates(previous, incrementalStart.ctx, incrementalStart.laidOutThrough + 1);
                }
            }
        }
        // A layout of the whole document, as calculate() makes it, records the pages that show a story: when the
        // fields of the stories change only them, the pass that follows keeps the body (_finishIncrementalLayout).
        if (
            mode === 'paginated' &&
            incrementalStart.sectionIndex === 0 &&
            incrementalStart.paragraphIndex === 0 &&
            incrementalStart.layoutAnchor == null &&
            incrementalStart.ctx.skeleton.pages.length === 0
        ) {
            recordStoryPageCreations(incrementalStart.ctx);
        }
        // The first-open anchor only prioritizes the initial viewport; it does not
        // represent mutated content. Carry invalidation across generations only
        // after a publishable checkpoint already exists.
        this._pendingInvalidationAnchor = hasPublishedCheckpoint ? invalidationAnchor ?? null : null;

        this._activeLayout = {
            generation,
            reason,
            mode,
            publicationBaseSkeleton: previousSkeleton,
            ctx: incrementalStart.ctx,
            sectionIndex: incrementalStart.sectionIndex,
            paragraphIndex: incrementalStart.paragraphIndex,
            sectionInitialized: cleanStart != null && cleanStart.start.pageTail !== true,
            sectionBreakConfig: cleanStart?.start.pageTail === true ? null : cleanStart?.sectionBreakConfig ?? null,
            layoutAnchor: incrementalStart.layoutAnchor,
            priorityAnchor: priorityAnchor ?? null,
            minimumPublicationHeight: mode === 'continuous' && headingVisibilityChanged && this._skeletonData != null
                ? layoutOptions?.minimumPublicationHeight ?? 0
                : 0,
            priorityPageIndex,
            priorityPageEnd,
            interactionPageTail: incrementalStart.interactionPageTail,
            interactionPageComplete: false,
            interactionWindowComplete: false,
            interactionWindowResume: null,
            invalidation: invalidation ?? null,
            laidOutThrough: incrementalStart.laidOutThrough,
            stableLaidOutThrough: -1,
            complete: false,
            cancelled: false,
            processedBlockCount: incrementalStart.processedBlockCount,
            totalBlockCount: topLevelBlocks.length,
            startedAt: getLayoutNow(),
            maxBlockDuration: 0,
            pendingTableBuild: null,
            pendingSlicedTableBuild: null,
            pendingParagraphCheckpoint: null,
            stablePageCount: Math.max(0, incrementalStart.ctx.skeleton.pages.length - 1),
            finalizedPageCount: Math.max(0, incrementalStart.ctx.skeleton.pages.length - 1),
            anchorPublished: false,
            lastPublishedPageCount: incrementalStart.ctx.skeleton.pages.length > 0
                ? Math.max(0, incrementalStart.ctx.skeleton.pages.length - 1)
                : 0,
            lastPublishedBlockCount: incrementalStart.processedBlockCount,
            publicationRevision: 0,
            reuseUnaffectedTail: layoutOptions?.reuseUnaffectedTail !== false,
            paginationRevision: 0,
            fieldRestartShownPageCount: 0,
            allowMetadataOnlyStructuralTailReuse: layoutOptions?.allowMetadataOnlyStructuralTailReuse === true,
            reusedTail: false,
            tailConvergencePageCount: incrementalStart.ctx.skeleton.pages.length,
            dirtyRetries: new Map(),
            preparedHyphenationNodes: new WeakSet(),
            publishedPageCopies: new WeakMap(),
            pendingHyphenation: null,
            hyphenationError: null,
            waitForHyphenationPatterns: layoutOptions?.waitForHyphenationPatterns === true,
            cleanStart: cleanStart?.start,
        };
        if (cleanStart != null) {
            // The pages before the start are the layout's own: they are stable, and so is the restart's tail search.
            const state = this._activeLayout;
            state.reuseUnaffectedTail = false;
            state.stablePageCount = cleanStart.start.pageIndex;
            state.finalizedPageCount = cleanStart.start.pageIndex;
            state.lastPublishedPageCount = Math.min(state.lastPublishedPageCount, cleanStart.start.pageIndex);
        }

        return generation;
    }

    /**
     * The fields of the layout of an edit (_carryStoryFields); the pages kept from the layout before bring the
     * stories they were laid out with.
     */
    private _prepareEditFields(ctx: ILayoutContext, prefix: IDocumentSkeletonPage[]): void {
        this._carryStoryFields(ctx);
        recordStoryPageCreations(ctx);
        this._pushStoryPageCreations(ctx, prefix);
    }

    /**
     * The fields of a layout after an edit: the stories show the page count and numbers of the layout before while
     * it goes on (the end settles them as calculate() does: it keeps the body when the stories take the same room, and
     * lays it out again when they do not), and the bookmarks have no pages, as in a first layout (a page known before
     * would go in place as other glyphs than a first layout shapes).
     */
    private _carryStoryFields(ctx: ILayoutContext): void {
        ctx.fieldReferencePages = undefined;
        const fields = this._completedFieldState;
        if (!ctx.hasPageCountDependentFields || fields == null || fields.cycle || ctx.fieldPageCount == null) {
            ctx.fieldPageCount = undefined;
            return;
        }
        ctx.headerFooterFieldPageNumbers = fields.storyPageNumbers == null
            ? undefined
            : new Map([...fields.storyPageNumbers].map(([key, numbers]) => [key, numbers.map((number) => ({ ...number }))]));
        ctx.fieldPageCountCarried = true;
    }

    /** The stories the pages kept from the layout before were created with, recorded for the field retry. */
    private _pushStoryPageCreations(ctx: ILayoutContext, pages: IDocumentSkeletonPage[], numberShift = 0): void {
        if (ctx.storyPageCreations == null) {
            return;
        }
        for (const page of pages) {
            let creation = getStoryPageCreation(page);
            if (creation == null) {
                continue;
            }
            if (creation.page !== page || numberShift !== 0) {
                creation = { ...creation, page, pageNumber: creation.pageNumber + numberShift };
                setStoryPageCreation(page, creation);
            }
            ctx.storyPageCreations.push(creation);
        }
    }

    /**
     * Whether the pages of the layout before from `from` can take numbers shifted by `shift`: their numbers follow
     * each other to the end (no section restarts the numbering), and for an odd shift nothing depends on the parity
     * of a page (stories of even pages, sections that start on an odd or even page, drawings placed from the inside
     * margin). `pageShift` is the shift of their indexes, which a shift of the numbers must follow.
     */
    private _canShiftPageNumbers(pages: IDocumentSkeletonPage[], from: number, shift: number, pageShift: number): boolean {
        if (shift !== pageShift) {
            return false;
        }
        for (let index = from + 1; index < pages.length; index++) {
            if (pages[index].pageNumber !== pages[index - 1].pageNumber + 1) {
                return false;
            }
        }
        if (shift % 2 === 0) {
            return true;
        }
        const snapshot = this.getViewModel().getSnapshot();
        const style = snapshot.documentStyle;
        const sections = snapshot.body?.sectionBreaks ?? [];
        if (
            style.evenAndOddHeaders === BooleanNumber.TRUE ||
            sections.some((section) => section.evenAndOddHeaders === BooleanNumber.TRUE ||
                section.sectionType === SectionType.EVEN_PAGE || section.sectionType === SectionType.ODD_PAGE)
        ) {
            return false;
        }
        const drawings = Object.values(snapshot.drawings ?? {}) as Array<{ docTransform?: { positionH?: object; positionV?: object } }>;
        return !drawings.some((drawing) => [drawing.docTransform?.positionH, drawing.docTransform?.positionV]
            .some((position) => position != null && (position as { evenPosOffset?: number }).evenPosOffset != null));
    }

    /**
     * The start of the layout of an edit of a paginated document: the clean start of the layout before it that is
     * nearest before the edit (layout-map.ts), with the data of that start, as a layout from the map would begin
     * there; the pages before it are those of the layout before. The fields start as in a first layout, so that the
     * end of the layout settles them as calculate() does. Null when the layout before has no such start.
     */
    private _prepareCleanEditStart(invalidation: IDocumentLayoutInvalidation): {
        incrementalStart: ReturnType<DocumentSkeleton['_prepareIncrementalLayoutStart']>;
        sectionBreakConfig: ISectionBreakConfig;
        start: ICleanEditStart;
    } | null {
        const previous = this._lastCompleteSkeletonData;
        if (previous == null || previous.pages.length === 0 || this._skeletonData !== previous) {
            return null;
        }
        let editPage = previous.pages.findIndex((page) => page.ed >= invalidation.oldStart);
        if (editPage < 0) {
            editPage = previous.pages.length - 1;
        }
        const map = this._layoutMapUpTo(editPage);
        if (map == null) {
            return null;
        }
        let startPageIndex = editPage;
        while (startPageIndex >= 0 && (map.pages[startPageIndex].start == null || map.pages[startPageIndex].st > invalidation.oldStart)) {
            startPageIndex--;
        }
        // A start at the row of the edit, when it is nearer than the clean starts of the map (_findEditRowStart).
        const rowStart = this._findEditRowStart(invalidation, previous, editPage);
        // a table that starts on the page of its row is laid out from that row after the blocks before it, from the
        // start of the map on that page
        const plan = rowStart?.plan != null && map.pages[rowStart.pageIndex]?.start != null && map.pages[rowStart.pageIndex].start!.tableRow == null &&
            rowStart.pageIndex >= startPageIndex
            ? rowStart.plan
            : null;
        if (plan != null) {
            startPageIndex = rowStart!.pageIndex;
        } else if (rowStart?.entry != null && rowStart.pageIndex > startPageIndex) {
            startPageIndex = rowStart.pageIndex;
        }
        if (startPageIndex < 0) {
            return null;
        }
        const fromRow = plan == null && rowStart?.entry != null && rowStart.pageIndex === startPageIndex ? rowStart : null;
        if (rowStart != null && fromRow == null && plan == null) {
            this._editStartRefusal = rowStart.plan != null ? 'first page without a clean start or lines' : 'a clean start of the map nearer';
        }
        const entry = fromRow?.entry ?? map.pages[startPageIndex];
        const start = fromRow?.entry?.start ?? entry.start!;
        const viewModel = this.getViewModel();
        const sections = viewModel.getChildren();
        const sectionNode = sections[start.section];
        const blockNode = sectionNode?.children[start.block];
        const tableNode = blockNode?.children.length === 1 && blockNode.children[0].nodeType === DataStreamTreeNodeType.TABLE
            ? blockNode.children[0]
            : null;
        if (blockNode == null || (start.tableRow != null && tableNode == null)) {
            return null;
        }
        const blockStart = getBlockFlowStart(blockNode);
        const ctx = this._prepareLayoutContext();
        const prefix = previous.pages.slice(0, startPageIndex);
        this._prepareEditFields(ctx, prefix);
        this._copySkeletonResources(previous, ctx.skeletonResourceReference, Math.min(blockNode.startIndex, blockStart));
        // The counters of the lists before the block, as the map writes them.
        const paragraphs = new Map((ctx.viewModel.getBody()?.paragraphs ?? []).map((paragraph) => [paragraph.startIndex, paragraph]));
        ctx.skeletonResourceReference.skeListLevel?.clear();
        for (const [listId, levels] of fromRow?.lists ?? map.lists[start.lists] ?? []) {
            ctx.skeletonResourceReference.skeListLevel?.set(listId, levels.map((level) => level == null
                ? []
                : [{ paragraph: (paragraphs.get(level[0]) ?? { startIndex: level[0] }) as IParagraphList['paragraph'], bullet: JSON.parse(JSON.stringify(level[1])) }]));
        }
        // The states the layout before wrote down for the blocks before the start: the map of the edited document.
        this._copyBodyBlockStates(previous, ctx, blockNode.startIndex, start.tableRow != null ? blockStart : undefined);
        ctx.skeleton.pages.push(...prefix);
        const sectionBreakConfig = prepareSectionBreakConfig(ctx, start.section);
        sectionBreakConfig.pageNumberStart = start.pageNumberStart;
        ctx.sectionBreakConfigCache.set(sectionNode.endIndex, sectionBreakConfig);
        const page = createSkeletonPage(ctx, sectionBreakConfig, ctx.skeletonResourceReference, entry.number, start.breakType);
        copyPageBoundaryMetadata(page, {
            breakType: start.breakType,
            isExplicitPageBreak: start.explicitPageBreak,
            isNaturalPageOverflow: start.naturalPageOverflow,
        } as IDocumentSkeletonPage);
        page.parent = ctx.skeleton;
        ctx.skeleton.pages.push(page);
        if (fromRow?.prefixLines != null) {
            // the lines before the table on its first page, as the layout before finished them
            const column = page.sections[0].columns[0];
            for (const line of fromRow.prefixLines) {
                line.parent = column;
                column.lines.push(line);
            }
            const source = previous.pages[startPageIndex];
            copyMovedLinesMark(source, page);
        }
        let pendingRowBuild: ReturnType<typeof startTableSkeletonsBuildFromRow> = null;
        if (start.tableRow != null && tableNode != null) {
            // the page the table measures its rows on stands for the page before: it is not a page of the document
            const creationCount = ctx.storyPageCreations?.length;
            const measurePage = createSkeletonPage(ctx, sectionBreakConfig, ctx.skeletonResourceReference, fromRow?.measureNumber ?? map.pages[startPageIndex - 1].number);
            if (creationCount != null) {
                ctx.storyPageCreations!.length = creationCount;
            }
            pendingRowBuild = startTableSkeletonsBuildFromRow(
                ctx,
                ctx.skeleton.pages[start.tableRow.tablePage],
                viewModel,
                tableNode,
                sectionBreakConfig,
                start.tableRow,
                measurePage,
                fromRow?.sliceRows
            );
        }
        if (start.tableRow != null && pendingRowBuild == null) {
            return null;
        }
        if (pendingRowBuild != null && start.tableRow?.sliceIndex === 0) {
            // the table is laid out in slices when its rows measured whole pass the room of a page
            pendingRowBuild.wholeHeightAbove = page.pageHeight - page.marginTop - page.marginBottom;
        }
        if (pendingRowBuild != null && fromRow?.wholeRowsAhead) {
            this._measureWholeRowsAhead(ctx, pendingRowBuild, fromRow.listTruncations);
        }
        const blocks = this._getTopLevelBlocks(sections);
        return {
            incrementalStart: {
                ctx,
                sectionIndex: start.section,
                paragraphIndex: start.block,
                layoutAnchor: null,
                laidOutThrough: (start.tableRow == null || fromRow?.prefixLines != null ? blockStart : entry.st) - 1,
                processedBlockCount: blocks.findIndex((block) => block.block === blockNode),
                interactionPageTail: null,
            },
            sectionBreakConfig,
            start: { pageIndex: startPageIndex, section: start.section, block: start.block, pendingRowBuild: pendingRowBuild ?? null, tablePlan: fromRow == null ? plan : null },
        };
    }

    /**
     * A start of the layout of an edit inside a table of the body, at the page where the row of the edit begins, with
     * the state the table had when it first measured that row (ITableRowStart): the page the row opens, or the page it
     * begins on after rows of the page before it, which the layout before finished and the layout takes as they are
     * (startTableSkeletonsBuildFromRow). The table must carry nothing across its rows that the state does not write down:
     * no merged rows, no lists in its cells, no rows kept with the next one; the page holds nothing before the table and
     * no notes, and the page before it lets no line or note go on to it. Null where there is no such start.
     */
    private _findEditRowStart(
        invalidation: IDocumentLayoutInvalidation,
        previous: IDocumentSkeletonCached,
        editPage: number
    ): {
        pageIndex: number;
        /** The start, or null for a table that starts on the page of its row: the start of the map there (plan). */
        entry: IDocumentLayoutMapPage | null;
        lists: DocumentLayoutMapLists;
        measureNumber: number;
        sliceRows?: IDocumentSkeletonRow[];
        plan?: IEditTablePlan;
        /** A start on the first page of the table: the lines before the table there, finished. */
        prefixLines?: IDocumentSkeletonLine[];
        /** The levels of the lists a row before the row took off (rollbackListCache), set after the rows measured whole. */
        listTruncations?: Map<string, Map<number, IParagraphList[]>>;
        /** The rows from the row are measured whole before the slices: the table has lists in its cells. */
        wholeRowsAhead?: boolean;
    } | null {
        const refuse = (reason: string) => {
            this._editStartRefusal = reason;
            return null;
        };
        this._editStartRefusal = null;
        const states = getBodyBlockStates(previous);
        if (states == null || !this._allowsCleanStarts(previous)) {
            return refuse('no clean starts');
        }
        const offset = invalidation.oldStart;
        const viewModel = this.getViewModel();
        const blocks = this._getTopLevelBlocks(viewModel.getChildren());
        const entry = blocks.find(({ block }) => block.children.length === 1 && block.children[0].nodeType === DataStreamTreeNodeType.TABLE &&
            block.children[0].startIndex < offset && offset < block.children[0].endIndex);
        const tableNode = entry?.block.children[0];
        const tableSource = tableNode == null ? null : viewModel.getTableByStartIndex(tableNode.startIndex)?.tableSource;
        if (entry == null || tableNode == null || tableSource == null || tableSource.textWrap === TableTextWrapType.WRAP) {
            return refuse('not in a table of the body');
        }
        const row = tableNode.children.findIndex((rowNode) => rowNode.startIndex <= offset && offset <= rowNode.endIndex);
        const recorded = states.tableRows.get(tableNode.startIndex)?.get(row);
        const blockState = states.blocks.get(entry.block.startIndex);
        if (row < 0 || recorded == null || blockState == null || recorded.opening > 0 || recorded.keptWithParagraph ||
            invalidation.oldStart < tableNode.children[row].startIndex) {
            return refuse(row < 0 || invalidation.oldStart < (tableNode.children[row]?.startIndex ?? 0) ? 'not in a row' : 'row state');
        }
        // Merged rows, lists in the cells and rows kept with the next one carry state across rows that the start does
        // not write down.
        const paragraphs = viewModel.getBody()?.paragraphs ?? [];
        const rowLists = states.tableRowLists.get(tableNode.startIndex)?.get(row);
        if (tableSource.tableRows.some((item) => item.tableCells.some((cell) => (cell.rowSpan ?? 1) > 1))) {
            return refuse('merged rows');
        }
        const cellLists = paragraphs.some((paragraph) => paragraph.startIndex > tableNode.startIndex && paragraph.startIndex < tableNode.endIndex && paragraph.bullet != null);
        if (rowLists == null && cellLists) {
            return refuse('lists without counters');
        }
        if (tableNode.children.some((rowNode) => {
            const first = rowNode.children[0]?.children[0]?.children[0];
            return first?.nodeType === DataStreamTreeNodeType.PARAGRAPH &&
                viewModel.getParagraph(first.endIndex)?.paragraphStyle?.keepNext === BooleanNumber.TRUE;
        })) {
            return refuse('rows kept with the next');
        }
        // The pages of the table in the layout before, and the slice the row first shows in.
        const sliceOf = (page: IDocumentSkeletonPage) => [...page.skeTables.values()].find((slice) => getTableIdAndSliceIndex(slice.tableId).tableId === tableSource.tableId);
        const tablePage = previous.pages.findIndex((page) => sliceOf(page) != null);
        let pageIndex = -1;
        for (let index = Math.max(0, tablePage); index <= editPage && index < previous.pages.length; index++) {
            if (sliceOf(previous.pages[index])?.rows.some((item) => !item.isRepeatRow && item.index === row)) {
                pageIndex = index;
                break;
            }
        }
        const page = previous.pages[pageIndex];
        const before = previous.pages[pageIndex - 1];
        const slice = page == null ? undefined : sliceOf(page);
        if (tablePage < 0 || page == null || before == null || slice == null || pageIndex < tablePage) {
            return refuse('no page of the row');
        }
        const sliceIndex = getTableIdAndSliceIndex(slice.tableId).sliceIndex;
        const opensPage = sliceIndex === recorded.sliceIndex + 1;
        if (!opensPage && sliceIndex !== recorded.sliceIndex) {
            return refuse('slice');
        }
        const firstPage = pageIndex === tablePage;
        if (firstPage && (opensPage || sliceIndex !== 0 || recorded.room <= 0 || !recorded.precomputed)) {
            return refuse('first page');
        }
        // The page holds nothing before the table, one section and no drawing of the body; nothing goes on to it from
        // the page before but the table, no note either. Its notes are those of the row of the edit and of the rows after
        // it: the notes of the table start on the page with nothing of the rows before the row, and a note of those rows
        // takes room on the page that the start does not give it (the Mosaico of Golden Group, page 300: the note of the
        // row before, which the page cut to give room to the row of the edit, came whole, and the row went to the next
        // page, a page more). A page the row opens is measured as the page before, which then holds no notes.
        const noNotes = (target: IDocumentSkeletonPage) => (target.notes?.length ?? 0) === 0 && (target.noteDecorations?.length ?? 0) === 0;
        const ownNotes = (target: IDocumentSkeletonPage) => !(target.notes ?? []).some((note) => note.continued || note.referenceIndex < tableNode.children[row].startIndex) &&
            (target.noteDecorations ?? []).every((decoration) => decoration.kind === 'separator');
        // On the first page of the table, the blocks before it are laid out from the start of the page (tablePlan): the
        // page must be a clean start of the map, which _prepareCleanEditStart checks.
        if (page.sections.length !== 1 || page.isLayoutPlaceholder) {
            return refuse('page');
        }
        if (page.skeDrawings.size > 0) {
            return refuse('drawings');
        }
        if (hasMovedLines(page) || hasMovedLines(before)) {
            return refuse('moved lines');
        }
        if (opensPage ? !noNotes(page) || !noNotes(before) : !ownNotes(page)) {
            return refuse(opensPage ? 'notes (row opens the page)' : (page.notes ?? []).some((note) => note.continued) ? 'continued notes' : 'notes of the rows before');
        }
        if ((!firstPage && slice.top > 0.001) ||
            (!firstPage && page.sections.some((section) => section.columns.some((column) => column.lines.some((line) => line.top < slice.top + slice.height - 0.001 && line.st < tableNode.startIndex))))) {
            return refuse('content before the table');
        }
        let sliceRows: IDocumentSkeletonRow[] | undefined;
        if (!opensPage) {
            // the rows of the slice before the row of the edit, finished by the layout before: copies of them
            const kept = slice.rows.slice(0, slice.rows.findIndex((item) => !item.isRepeatRow && item.index === row));
            if (kept.length !== recorded.sliceRows || kept.some((item) => !item.isRepeatRow && item.index >= row)) {
                return refuse('rows of the slice');
            }
            const holder = clonePageFlowForPublish({
                ...page,
                sections: [],
                skeDrawings: new Map(),
                skeColumnGroups: new Map(),
                skeTables: new Map([[slice.tableId, { ...slice, rows: kept }]]),
            });
            sliceRows = [...holder.skeTables.values()][0].rows;
        }
        const { opening: _opening, keptWithParagraph: _kept, ...tableRow } = recorded;
        // A row before the row of the edit that the slices laid out again for its notes took the items of its cells,
        // and of the cells after it, off the counters of the lists (rollbackListCache): the counters before the row are
        // not those the whole measure wrote down, and the start is not taken.
        const listTruncations: Map<string, Map<number, IParagraphList[]>> | undefined = undefined;
        if (cellLists && [...states.tableListRollbacks.get(tableNode.startIndex) ?? []].some((rolled) => rolled < row)) {
            return refuse('lists of rows laid out again for their notes');
        }
        const counters = rowLists;
        const lists = serializeListState(counters ?? blockState.lists);
        // On the first page of the table, the lines of the blocks before it, as the layout before finished them: the
        // start without a clean start of the map there takes them (prefixLines). Notes they refer to would be notes of
        // the page the table's notes do not see. Only lines: a page that also holds the slice of another table, as one
        // that ends at its top (the Mosaico, page 305), drawings or column groups, starts at the start of the map.
        let prefixLines: IDocumentSkeletonLine[] | undefined;
        const column = page.sections[0]?.columns[0];
        const onlyLines = page.skeDrawings.size === 0 && page.skeColumnGroups.size === 0 &&
            [...page.skeTables.values()].every((slice) => getTableIdAndSliceIndex(slice.tableId).tableId === tableSource.tableId);
        if (firstPage && onlyLines && page.sections[0].columns.length === 1 && column != null) {
            const before = column.lines.filter((line) => line.paragraphIndex < tableNode.startIndex);
            if ((page.notes ?? []).every((note) => note.referenceIndex >= tableNode.startIndex) &&
                before.length > 0 && before.every((line, index) => column.lines[index] === line)) {
                const holder = clonePageFlowForPublish({ ...page, skeTables: new Map(), skeDrawings: new Map(), skeColumnGroups: new Map() });
                prefixLines = holder.sections[0].columns[0].lines.slice(0, before.length);
            }
        }
        if (firstPage) {
            return {
                pageIndex,
                entry: prefixLines == null
                    ? null
                    : {
                        st: page.st,
                        ed: page.ed,
                        number: page.pageNumber,
                        geometry: -1,
                        start: {
                            tableRow: { ...tableRow, tablePage },
                            section: entry.sectionIndex,
                            block: entry.paragraphIndex,
                            pageNumberStart: page.pageNumberStart ?? 1,
                            breakType: page.breakType,
                            lists: -1,
                            ...(page.isExplicitPageBreak == null ? {} : { explicitPageBreak: page.isExplicitPageBreak }),
                            ...(page.isNaturalPageOverflow == null ? {} : { naturalPageOverflow: page.isNaturalPageOverflow }),
                        },
                    },
                prefixLines,
                sliceRows,
                lists,
                measureNumber: page.pageNumber,
                listTruncations,
                wholeRowsAhead: cellLists,
                plan: {
                    tableStart: tableNode.startIndex,
                    tableRow,
                    sliceRows: sliceRows!,
                    lists,
                    listTruncations,
                    wholeRowsAhead: cellLists,
                    rows: {
                        starts: states.tableRows.get(tableNode.startIndex),
                        lists: states.tableRowLists.get(tableNode.startIndex),
                        measures: states.tableRowMeasures.get(tableNode.startIndex),
                        rollbacks: states.tableListRollbacks.get(tableNode.startIndex),
                    },
                },
            };
        }
        return {
            pageIndex,
            entry: {
                st: page.st,
                ed: page.ed,
                number: page.pageNumber,
                geometry: -1,
                start: {
                    tableRow: { ...tableRow, tablePage },
                    section: entry.sectionIndex,
                    block: entry.paragraphIndex,
                    pageNumberStart: page.pageNumberStart ?? 1,
                    breakType: page.breakType,
                    lists: -1,
                    ...(page.isExplicitPageBreak == null ? {} : { explicitPageBreak: page.isExplicitPageBreak }),
                    ...(page.isNaturalPageOverflow == null ? {} : { naturalPageOverflow: page.isNaturalPageOverflow }),
                },
            },
            // the counters before the row: where its items are counted (tableRowLists), or before the table when its
            // cells have no items
            lists,
            measureNumber: opensPage ? before.pageNumber : page.pageNumber,
            sliceRows,
            listTruncations,
            wholeRowsAhead: cellLists,
        };
    }

    private _prepareIncrementalLayoutStart(
        anchor: number | undefined,
        mode: DocumentLayoutMode,
        invalidation?: IDocumentLayoutInvalidation,
        preserveInteractionWindow = false,
        reuseInteractionPagePrefix = false
    ): {
        ctx: ILayoutContext;
        sectionIndex: number;
        paragraphIndex: number;
        layoutAnchor: Nullable<number>;
        laidOutThrough: number;
        processedBlockCount: number;
        interactionPageTail: Nullable<IInteractionPageTail>;
    } {
        const ctx = this._prepareLayoutContext();
        // Canonical suffix recovery starts from the last complete skeleton. Main's
        // protected interaction page may instead advance from the preceding edit's
        // published page so each typing generation maps only one mutation delta.
        const previousSkeleton = this._lastCompleteSkeletonData ?? this._skeletonData;
        const interactionSkeleton = reuseInteractionPagePrefix
            ? this._skeletonData ?? previousSkeleton
            : previousSkeleton;
        const sections = this.getViewModel().getChildren();
        const continuousPrefix = mode === 'continuous'
            ? this._prepareContinuousPrefix(ctx, previousSkeleton, sections, anchor)
            : null;
        if (continuousPrefix != null) {
            return continuousPrefix;
        }

        if (anchor == null || previousSkeleton == null || previousSkeleton.pages.length === 0) {
            return {
                ctx,
                sectionIndex: 0,
                paragraphIndex: 0,
                layoutAnchor: null,
                laidOutThrough: -1,
                processedBlockCount: 0,
                interactionPageTail: null,
            };
        }

        const blocks = this._getTopLevelBlocks(sections);
        const getBlockFlowStart = (block: (typeof blocks)[number]['block']) =>
            block.children.length === 1 && block.children[0].nodeType === DataStreamTreeNodeType.TABLE
                ? block.children[0].startIndex
                : block.startIndex;
        const blockContainsOffset = (block: (typeof blocks)[number]['block'], offset: number) =>
            (offset >= block.startIndex && offset <= block.endIndex) ||
            block.children.some((child) => offset >= child.startIndex && offset <= child.endIndex);
        const anchorBlockIndex = blocks.findIndex(({ block }) => blockContainsOffset(block, anchor));
        if (anchorBlockIndex < 0) {
            return {
                ctx,
                sectionIndex: 0,
                paragraphIndex: 0,
                layoutAnchor: null,
                laidOutThrough: -1,
                processedBlockCount: 0,
                interactionPageTail: null,
            };
        }

        const previousAnchor = mapCurrentOffsetToPrevious(anchor, invalidation);
        const anchorPageIndex = this._findBodyPageIndex(previousSkeleton.pages, previousAnchor);
        const hasEarlierOverlappingRange = anchorPageIndex > 0 && previousSkeleton.pages
            .slice(0, anchorPageIndex)
            .some((page) => previousAnchor >= page.st && previousAnchor <= page.ed);
        const anchorBlockOwnsTable = blocks[anchorBlockIndex].block.children.some(
            (child) => child.nodeType === DataStreamTreeNodeType.TABLE &&
                anchor >= child.startIndex &&
                anchor <= child.endIndex
        );
        const canResumePlainParagraph = blocks[anchorBlockIndex].block.nodeType === DataStreamTreeNodeType.PARAGRAPH &&
            blocks[anchorBlockIndex].block.children.length === 0;
        // A Modern page can contain the entire document. Paginated tail reuse
        // deep-clones that page in one atomic step, bypassing the slice budget.
        if (mode === 'paginated' && reuseInteractionPagePrefix && invalidation != null && canResumePlainParagraph &&
            !previousSkeleton.pages[anchorPageIndex]?.notes?.length) {
            const interactionPreviousAnchor = mapCurrentOffsetToPrevious(anchor, invalidation);
            const interactionPageIndex = interactionSkeleton == null
                ? -1
                : this._findBodyPageIndex(interactionSkeleton.pages, interactionPreviousAnchor);
            const paginatedPrefix = this._preparePaginatedParagraphPrefix(
                ctx,
                interactionSkeleton ?? previousSkeleton,
                blocks[anchorBlockIndex],
                anchorBlockIndex,
                interactionPageIndex,
                invalidation
            );
            if (paginatedPrefix != null) {
                return paginatedPrefix;
            }
        }
        if (hasEarlierOverlappingRange && !anchorBlockOwnsTable && !canResumePlainParagraph) {
            return {
                ctx,
                sectionIndex: 0,
                paragraphIndex: 0,
                layoutAnchor: anchor,
                laidOutThrough: -1,
                processedBlockCount: 0,
                interactionPageTail: null,
            };
        }

        let startBlockIndex = anchorBlockIndex;
        let startPageIndex = this._findBodyPageIndex(
            previousSkeleton.pages,
            mapCurrentOffsetToPrevious(getBlockFlowStart(blocks[startBlockIndex].block), invalidation)
        );
        if (startPageIndex <= 0) {
            return {
                ctx,
                sectionIndex: 0,
                paragraphIndex: 0,
                layoutAnchor: null,
                laidOutThrough: -1,
                processedBlockCount: 0,
                interactionPageTail: null,
            };
        }

        // A block may span pages, and a page may start with the tail of an earlier block.
        // Walk back to the first top-level block contributing to the rebuild page so the
        // retained prefix and recomputed suffix meet only at a stable block boundary.
        // Include page zero: an explicit page-break paragraph can rewind there
        // while still pointing past the cover content that must also be rebuilt.
        while (startPageIndex >= 0) {
            const previousPage = previousSkeleton.pages[startPageIndex];
            const pageStart = Math.min(getFirstBodyFlowCharIndex(previousPage), ...(previousPage.notes ?? []).map((note) => note.referenceIndex));
            const currentPageStart = mapPreviousOffsetToCurrent(pageStart, invalidation);
            const firstPageBlockIndex = blocks.findIndex(({ block }) => blockContainsOffset(block, currentPageStart));
            if (firstPageBlockIndex < 0 || firstPageBlockIndex >= startBlockIndex) {
                break;
            }

            startBlockIndex = firstPageBlockIndex;
            const earlierPageIndex = this._findBodyPageIndex(
                previousSkeleton.pages,
                mapCurrentOffsetToPrevious(getBlockFlowStart(blocks[startBlockIndex].block), invalidation)
            );
            if (earlierPageIndex < 0 || earlierPageIndex >= startPageIndex) {
                break;
            }
            startPageIndex = earlierPageIndex;
        }

        // The first top-level glyph on a table-continuation page may belong to a
        // cell paragraph rather than to the outer table block. A checkpoint made
        // there cannot restore the table iterator state and produces one-page row
        // fragments when the suffix is laid out. Rewind to the outermost table
        // that crosses the proposed checkpoint page so the rebuilt suffix starts
        // from a real document block boundary.
        const checkpointStart = getBlockFlowStart(blocks[startBlockIndex].block);
        const crossingTables = (ctx.dataModel.getBody()?.tables ?? [])
            .filter((table) => table.startIndex < checkpointStart && table.endIndex >= checkpointStart);
        crossingTables.sort((left, right) => left.startIndex - right.startIndex);
        const crossingTable = crossingTables[0];
        if (crossingTable != null) {
            // A paragraph that owns a table starts at the table's structural end
            // token. Resuming that paragraph after retaining the table lays the
            // table owner twice and creates a one-character, full-height page.
            // Table iterator checkpoints are not serializable yet, so rebuild
            // cooperatively from the start while the previous skeleton stays on
            // screen. This path converges exactly with synchronous pagination.
            return {
                ctx,
                sectionIndex: 0,
                paragraphIndex: 0,
                layoutAnchor: anchor,
                laidOutThrough: -1,
                processedBlockCount: 0,
                interactionPageTail: null,
            };
        }

        const start = blocks[startBlockIndex];
        const previousPage = previousSkeleton.pages[startPageIndex];
        const sectionBreakConfig = prepareSectionBreakConfig(ctx, start.sectionIndex);
        sectionBreakConfig.pageNumberStart = previousPage.pageNumberStart;

        this._copySkeletonResources(
            previousSkeleton,
            ctx.skeletonResourceReference,
            checkpointStart
        );
        // A single contiguous body edit can project the retained interaction island.
        // Disjoint body edits deliberately take the canonical recovery path because
        // one scalar invalidation cannot map every retained offset without ambiguity.
        const retainedPages = previousSkeleton.pages.slice(0, startPageIndex).map((page) => {
            if (!preserveInteractionWindow || invalidation == null || page.ed < invalidation.oldStart) {
                return page;
            }
            if (page.st < invalidation.oldEnd) {
                return clonePageLayoutPlaceholderForPublish(page);
            }
            const retainedPage = clonePageFlowForShift(page);
            shiftPageCharacterOffsets(retainedPage, invalidation.newEnd - invalidation.oldEnd);
            return retainedPage;
        });
        ctx.skeleton.pages.push(...retainedPages);
        const rebuiltPage = createSkeletonPage(
            ctx,
            sectionBreakConfig,
            ctx.skeletonResourceReference,
            previousPage.pageNumber
        );
        copyPageBoundaryMetadata(rebuiltPage, previousPage);
        ctx.skeleton.pages.push(rebuiltPage);

        return {
            ctx,
            sectionIndex: start.sectionIndex,
            paragraphIndex: start.paragraphIndex,
            layoutAnchor: start.block.endIndex,
            laidOutThrough: checkpointStart - 1,
            processedBlockCount: startBlockIndex,
            interactionPageTail: null,
        };
    }

    private _preparePaginatedParagraphPrefix(
        ctx: ILayoutContext,
        previousSkeleton: IDocumentSkeletonCached,
        anchorEntry: ITopLevelBlockEntry,
        anchorBlockIndex: number,
        anchorPageIndex: number,
        invalidation?: IDocumentLayoutInvalidation
    ): Nullable<{
        ctx: ILayoutContext;
        sectionIndex: number;
        paragraphIndex: number;
        layoutAnchor: Nullable<number>;
        laidOutThrough: number;
        processedBlockCount: number;
        interactionPageTail: Nullable<IInteractionPageTail>;
    }> {
        const previousPage = previousSkeleton.pages[anchorPageIndex];
        const previousSection = previousPage?.sections[0];
        const previousColumn = previousSection?.columns[0];
        if (
            previousPage == null ||
            previousPage.sections.length !== 1 ||
            previousSection?.columns.length !== 1 ||
            previousColumn == null ||
            previousPage.skeDrawings.size > 0 ||
            previousPage.skeTables.size > 0 ||
            previousPage.skeColumnGroups.size > 0
        ) {
            return null;
        }

        const previousAnchorStart = mapCurrentOffsetToPrevious(anchorEntry.block.startIndex, invalidation);
        const previousAnchorEnd = mapCurrentOffsetToPrevious(anchorEntry.block.endIndex, invalidation);
        const mappedPreviousAnchorEnd = mapPreviousOffsetToCurrent(previousAnchorEnd, invalidation);
        const previousParagraphEnd = previousColumn.lines.find(
            (line) => line.paragraphIndex >= previousAnchorStart
        )?.paragraphIndex;
        if (invalidation != null && invalidation.oldStart < previousAnchorStart) {
            return null;
        }
        const retainedLines = previousColumn.lines
            .filter((line) => line.ed < previousAnchorStart)
            .map((line) => cloneLineFlowForPublish(line));
        if (retainedLines.length === 0 && previousAnchorStart < getFirstBodyFlowCharIndex(previousPage)) {
            // A continued paragraph must be rebuilt from the page where it starts.
            return null;
        }
        const lastRetainedLine = retainedLines[retainedLines.length - 1];
        if (lastRetainedLine != null) {
            lastRetainedLine.lineHeight = Math.max(0, lastRetainedLine.lineHeight - lastRetainedLine.marginBottom);
            lastRetainedLine.marginBottom = 0;
        }
        // A page-first paragraph has an empty prefix. It can still reuse the
        // page tail if shaping preserves its geometry; the same checks below
        // reject line wraps, structural edits and non-paragraph page content.
        const retainedEnd = lastRetainedLine?.ed ?? anchorEntry.block.startIndex - 1;
        // The finalized source page stores aggregate metrics for every line that
        // used to follow this prefix. Reusing those metrics after filtering the
        // lines makes the next paragraph start from the old page bottom; Enter can
        // then move a paragraph to the following page until background layout
        // replaces it. Rebuild all mutable flow metrics from the retained lines.
        const retainedHeight = retainedLines.reduce(
            (height, line) => Math.max(height, line.top + line.lineHeight),
            0
        );
        const retainedColumn: IDocumentSkeletonColumn = {
            ...previousColumn,
            lines: retainedLines,
            ed: retainedEnd,
            height: retainedHeight,
            width: previousPage.pageWidth - previousPage.marginLeft - previousPage.marginRight,
            isFull: false,
            parent: undefined,
        };
        for (const line of retainedLines) {
            line.parent = retainedColumn;
        }
        const retainedSection: IDocumentSkeletonSection = {
            ...previousSection,
            columns: [retainedColumn],
            ed: retainedEnd,
            height: previousPage.pageHeight - previousPage.marginTop - previousPage.marginBottom,
            parent: undefined,
        };
        retainedColumn.parent = retainedSection;
        const retainedPage: IDocumentSkeletonPage = {
            ...previousPage,
            sections: [retainedSection],
            ed: retainedEnd,
            height: retainedHeight,
            skeDrawings: new Map(),
            skeTables: new Map(),
            skeColumnGroups: new Map(),
            parent: undefined,
        };
        retainedSection.parent = retainedPage;

        this._copySkeletonResources(
            previousSkeleton,
            ctx.skeletonResourceReference,
            anchorEntry.block.startIndex
        );
        ctx.skeleton.pages.push(...previousSkeleton.pages.slice(0, anchorPageIndex), retainedPage);

        const previousPageEnd = getLastBodyFlowCharIndex(previousPage);
        const pageEnd = mapPreviousOffsetToCurrent(previousPageEnd, invalidation);
        const blocks = this._getTopLevelBlocks(this.getViewModel().getChildren());
        const nextBlockIndex = blocks.findIndex(({ block }, index) =>
            index > anchorBlockIndex && block.startIndex > pageEnd
        );
        const pageTailEnd = nextBlockIndex < 0 ? blocks.length : nextBlockIndex;
        const pageTailBlocks = blocks.slice(anchorBlockIndex, pageTailEnd);
        const terminal = pageTailBlocks.some(({ block }) => block.endIndex > pageEnd);
        // Reusing the old page tail is valid only when the edited paragraph still
        // maps to the same paragraph boundary. Enter and paragraph-boundary deletes
        // change that boundary; old wrapped lines then contain text owned by a new
        // block and cannot be spliced behind the recomputed paragraph.
        const canReusePageTail = invalidation != null &&
            previousParagraphEnd === previousAnchorEnd &&
            anchorEntry.block.endIndex === mappedPreviousAnchorEnd &&
            anchorEntry.block.endIndex <= pageEnd &&
            pageTailBlocks.length > 0 &&
            pageTailBlocks.every(({ block }) =>
                block.nodeType === DataStreamTreeNodeType.PARAGRAPH &&
                block.children.length === 0
            ) &&
            previousColumn.lines
                .filter((line) => line.paragraphIndex > previousAnchorEnd)
                .every((line) => line.bullet == null);
        const nextBlock = nextBlockIndex < 0 ? null : blocks[nextBlockIndex];
        const resumeBlockIndex = anchorBlockIndex + 1;
        const resumeBlock = blocks[resumeBlockIndex];

        return {
            ctx,
            sectionIndex: anchorEntry.sectionIndex,
            paragraphIndex: anchorEntry.paragraphIndex,
            layoutAnchor: anchorEntry.block.endIndex,
            laidOutThrough: anchorEntry.block.startIndex - 1,
            processedBlockCount: anchorBlockIndex,
            interactionPageTail: canReusePageTail
                ? {
                    previousSkeleton,
                    previousPage,
                    anchorEnd: anchorEntry.block.endIndex,
                    previousAnchorEnd,
                    pageEnd,
                    nextBlockIndex: pageTailEnd,
                    nextSectionIndex: nextBlock?.sectionIndex ?? this.getViewModel().getChildren().length,
                    nextParagraphIndex: nextBlock?.paragraphIndex ?? 0,
                    resumeBlockIndex,
                    resumeSectionIndex: resumeBlock?.sectionIndex ?? this.getViewModel().getChildren().length,
                    resumeParagraphIndex: resumeBlock?.paragraphIndex ?? 0,
                    terminal,
                }
                : null,
        };
    }

    private _prepareContinuousPrefix(
        ctx: ILayoutContext,
        previousSkeleton: Nullable<IDocumentSkeletonCached>,
        sections: ReturnType<DocumentViewModel['getChildren']>,
        anchor?: number
    ): Nullable<{
        ctx: ILayoutContext;
        sectionIndex: number;
        paragraphIndex: number;
        layoutAnchor: Nullable<number>;
        laidOutThrough: number;
        processedBlockCount: number;
        interactionPageTail: Nullable<IInteractionPageTail>;
    }> {
        if (anchor == null || previousSkeleton?.pages.length !== 1 || sections.length !== 1) {
            return null;
        }

        const previousPage = previousSkeleton.pages[0];
        // Typing can interrupt a viewport reflow before its new geometry replaces
        // the last complete checkpoint. Reusing that prefix would restore the old width.
        if (!hasCompatiblePageGeometry(previousPage, prepareSectionBreakConfig(ctx, 0))) {
            return null;
        }

        const previousSection = previousPage.sections[0];
        const previousColumn = previousSection?.columns[0];
        if (
            previousPage.sections.length !== 1 ||
            previousSection?.columns.length !== 1 ||
            previousColumn == null ||
            previousPage.skeDrawings.size > 0 ||
            previousPage.skeTables.size > 0 ||
            previousPage.skeColumnGroups.size > 0
        ) {
            return null;
        }

        const blocks = sections[0].children;
        const anchorBlockIndex = blocks.findIndex((block) => anchor >= block.startIndex && anchor <= block.endIndex);
        const anchorBlock = blocks[anchorBlockIndex];
        if (
            anchorBlockIndex <= 0 ||
            anchorBlock?.nodeType !== DataStreamTreeNodeType.PARAGRAPH
        ) {
            return null;
        }

        const retainedLines = previousColumn.lines
            .filter((line) => line.ed < anchorBlock.startIndex)
            .map((line) => cloneLineFlowForPublish(line));
        if (retainedLines.length === 0) {
            return null;
        }

        const lastRetainedLine = retainedLines[retainedLines.length - 1];
        // The following paragraph applied its collapsed top/bottom spacing to this
        // line during the previous layout. Undo that one boundary contribution so
        // laying the anchor paragraph applies it exactly once again.
        lastRetainedLine.lineHeight = Math.max(0, lastRetainedLine.lineHeight - lastRetainedLine.marginBottom);
        lastRetainedLine.marginBottom = 0;
        const retainedEnd = retainedLines[retainedLines.length - 1].ed;
        const retainedHeight = retainedLines.reduce(
            (height, line) => Math.max(height, line.top + line.lineHeight),
            0
        );
        const retainedColumn: IDocumentSkeletonColumn = {
            ...previousColumn,
            lines: retainedLines,
            ed: retainedEnd,
            height: retainedHeight,
            width: previousPage.pageWidth - previousPage.marginLeft - previousPage.marginRight,
            isFull: false,
            parent: undefined,
        };
        for (const line of retainedLines) {
            line.parent = retainedColumn;
        }
        const retainedSection: IDocumentSkeletonSection = {
            ...previousSection,
            columns: [retainedColumn],
            ed: retainedEnd,
            height: previousPage.pageHeight - previousPage.marginTop - previousPage.marginBottom,
            parent: undefined,
        };
        retainedColumn.parent = retainedSection;
        const retainedPage: IDocumentSkeletonPage = {
            ...previousPage,
            sections: [retainedSection],
            ed: retainedEnd,
            height: retainedHeight,
            skeDrawings: new Map(),
            skeTables: new Map(),
            skeColumnGroups: new Map(),
            parent: undefined,
        };
        retainedSection.parent = retainedPage;

        this._copySkeletonResources(
            previousSkeleton,
            ctx.skeletonResourceReference,
            anchorBlock.startIndex
        );
        ctx.skeleton.pages.push(retainedPage);

        return {
            ctx,
            sectionIndex: 0,
            paragraphIndex: anchorBlockIndex,
            layoutAnchor: anchorBlock.endIndex,
            laidOutThrough: anchorBlock.startIndex - 1,
            processedBlockCount: anchorBlockIndex,
            interactionPageTail: null,
        };
    }

    private _findBodyPageIndex(pages: IDocumentSkeletonPage[], charIndex: number): number {
        for (let pageIndex = 0; pageIndex < pages.length; pageIndex++) {
            if (hasRenderedNodeAtCharIndex(pages[pageIndex], charIndex)) {
                return pageIndex;
            }
        }

        // Structural tokens do not always have a glyph. Fall back to the aggregate
        // page range for those nodes, but prefer the concrete rendered node above:
        // ranges overlap when a table spans pages and would otherwise select its
        // first page for content that is actually rendered later.
        return pages.findIndex((page) => charIndex >= page.st && charIndex <= page.ed);
    }

    private _getTopLevelBlocks(sections: DataStreamTreeNode[]): ITopLevelBlockEntry[] {
        if (this._topLevelBlockSections === sections) {
            return this._topLevelBlocks;
        }

        const blocks: ITopLevelBlockEntry[] = [];
        for (let sectionIndex = 0; sectionIndex < sections.length; sectionIndex++) {
            const section = sections[sectionIndex];
            for (let paragraphIndex = 0; paragraphIndex < section.children.length; paragraphIndex++) {
                blocks.push({
                    block: section.children[paragraphIndex],
                    sectionIndex,
                    paragraphIndex,
                });
            }
        }
        this._topLevelBlockSections = sections;
        this._topLevelBlocks = blocks;
        return blocks;
    }

    private _copySkeletonResources(
        source: IDocumentSkeletonCached,
        target: ISkeletonResourceReference,
        endIndexExclusive: number
    ): void {
        for (const [key, value] of source.skeHeaders) {
            target.skeHeaders.set(key, value);
        }
        for (const [key, value] of source.skeFooters) {
            target.skeFooters.set(key, value);
        }
        for (const [key, value] of source.skeListLevel ?? []) {
            const levels = Array.from(
                value,
                (level) => (level ?? []).filter(({ paragraph }) => paragraph.startIndex < endIndexExclusive)
            );
            // a list none of whose paragraphs comes before is not counted yet, as in a first layout
            if (levels.some((level) => level.length > 0)) {
                target.skeListLevel?.set(key, levels);
            }
        }
        for (const [key, value] of source.drawingAnchor ?? []) {
            target.drawingAnchor?.set(key, new Map(
                [...value]
                    .filter(([paragraphIndex]) => paragraphIndex < endIndexExclusive)
                    .map(([paragraphIndex, anchor]) => [
                        paragraphIndex,
                        { ...anchor, elements: [...anchor.elements] },
                    ])
            ));
        }
    }

    cancelIncrementalLayout(generation?: number): void {
        const state = this._activeLayout;
        if (state == null || (generation != null && state.generation !== generation)) {
            return;
        }

        state.cancelled = true;
        this._activeLayout = null;
        this._layoutProgress$.next(this._getLayoutProgress(state));
    }

    stepIncrementalLayout(
        generation: number,
        budgetMs = 8,
        maxWorkUnits = Number.POSITIVE_INFINITY
    ): IDocumentLayoutProgress {
        return this._stepIncrementalLayout(generation, budgetMs, true, maxWorkUnits);
    }

    /**
     * Publishes at most one page that a previous layout slice has already
     * completed. It never advances shaping or pagination work.
     */
    publishIncrementalLayoutBacklog(generation: number): IDocumentLayoutProgress {
        const state = this._activeLayout;
        if (state?.generation === generation && state.mode === 'continuous') {
            const progress = this._getLayoutProgress(state);
            this._layoutProgress$.next(progress);
            return progress;
        }
        return this._stepIncrementalLayout(generation, 0, false, Number.POSITIVE_INFINITY);
    }

    private _stepIncrementalLayout(
        generation: number,
        budgetMs: number,
        advanceLayout: boolean,
        maxWorkUnits: number
    ): IDocumentLayoutProgress {
        const state = this._activeLayout;
        if (state == null || state.generation !== generation || state.cancelled) {
            return {
                generation,
                publicationRevision: 0,
                didPublish: false,
                didPublishAnchor: false,
                publishedPageCount: 0,
                reason: 'edit',
                mode: state?.mode ?? 'paginated',
                complete: false,
                cancelled: true,
                anchorReady: false,
                laidOutThrough: -1,
                stableLaidOutThrough: -1,
                pageCount: 0,
                processedBlockCount: 0,
                totalBlockCount: 0,
                estimatedPageCount: 0,
                estimatedHeight: 0,
                elapsedTime: 0,
                maxBlockDuration: 0,
                interactionWindowComplete: false,
            };
        }

        const sliceStartedAt = getLayoutNow();
        const normalizedMaxWorkUnits = Number.isFinite(maxWorkUnits)
            ? Math.max(1, Math.floor(maxWorkUnits))
            : Number.POSITIVE_INFINITY;
        let blocksProcessed = 0;

        if (advanceLayout) {
            while (!state.complete && !state.cancelled) {
                const blockStartedAt = getLayoutNow();
                this._advanceIncrementalLayout(state);
                const blockDuration = getLayoutNow() - blockStartedAt;
                state.maxBlockDuration = Math.max(state.maxBlockDuration, blockDuration);
                blocksProcessed++;
                if (state.pendingHyphenation != null) {
                    break;
                }

                if (
                    !state.complete &&
                    state.ctx.skeleton.pages.length > state.tailConvergencePageCount
                ) {
                    state.tailConvergencePageCount = state.ctx.skeleton.pages.length;
                    if (this._tryConvergeUnaffectedTail(state)) {
                        break;
                    }
                }

                if (
                    blocksProcessed >= normalizedMaxWorkUnits ||
                    (blocksProcessed > 0 && getLayoutNow() - sliceStartedAt >= budgetMs)
                ) {
                    break;
                }
            }
        }

        if (
            advanceLayout &&
            !state.complete &&
            !state.cancelled &&
            state.ctx.skeleton.pages.length > state.tailConvergencePageCount
        ) {
            state.tailConvergencePageCount = state.ctx.skeleton.pages.length;
            this._tryConvergeUnaffectedTail(state);
        }

        const preview = state.tablePreviewPublished;
        if (preview != null) {
            // the page of the caret, published while its table is laid out (_tryPublishTableCaretPage)
            state.tablePreviewPublished = undefined;
            this._dirty$.next(true);
            state.publicationRevision++;
            const previewProgress = this._getLayoutProgress(state, true, true);
            previewProgress.publishedPageCount = preview.publishedPageCount;
            this._layoutProgress$.next(previewProgress);
            return previewProgress;
        }

        const anchorReady = this._isPriorityAnchorReady(state);
        const pageCount = state.ctx.skeleton.pages.length;
        const shouldPublishPriority = state.priorityAnchor != null && anchorReady && !state.anchorPublished;
        // This resolution scans rendered flow, including spanning-table cells.
        // Its result is only used when the anchor can actually be published.
        const currentPriorityPageIndex = shouldPublishPriority
            ? this._findPublishablePriorityPageIndex(state)
            : -1;
        // A local edit can move the caret onto an adjacent physical page. Publishing
        // only through its page in the previous complete skeleton leaves the new
        // caret page private to the layout session and makes selection recreation
        // fail even though the anchor itself is already stable.
        const priorityPublishedPageCount = Math.max(
            state.priorityPageIndex + 1,
            currentPriorityPageIndex + 1
        );
        const stableComputedPageCount = state.complete
            ? pageCount
            : Math.max(
                Math.max(0, pageCount - 1),
                state.interactionPageComplete ? state.priorityPageIndex + 1 : 0
            );
        const hasStablePageToPublish = stableComputedPageCount > state.lastPublishedPageCount;
        const hasStableBlockToPublish = state.mode === 'continuous' &&
            state.processedBlockCount > state.lastPublishedBlockCount;
        const suppressPreAnchorPublication =
            state.reason === 'edit' &&
            state.priorityAnchor != null &&
            !state.anchorPublished;
        const canPublish = shouldPublishPriority || hasStablePageToPublish || hasStableBlockToPublish || state.complete;
        const publishedPageCount = state.mode === 'continuous'
            ? pageCount
            : state.complete
                ? state.reusedTail
                    ? pageCount
                    // A pass laid out again for its fields publishes at once the pages the pass before it showed:
                    // one page a slice from the first one took them off the screen.
                    : shouldPublishPriority
                        ? Math.min(pageCount, Math.max(state.lastPublishedPageCount, priorityPublishedPageCount, state.fieldRestartShownPageCount))
                        : Math.min(pageCount, Math.max(state.lastPublishedPageCount + 1, state.fieldRestartShownPageCount))
                : shouldPublishPriority
                    ? Math.max(state.lastPublishedPageCount, priorityPublishedPageCount)
                    : Math.min(stableComputedPageCount, state.lastPublishedPageCount + 1);
        let didPublish = false;
        let didPublishAnchor = false;
        if (
            !state.cancelled &&
            canPublish &&
            // Page-field retries are provisional until pagination and printed labels converge.
            (state.ctx.fieldCountCandidates == null || state.complete) &&
            (!suppressPreAnchorPublication || shouldPublishPriority || state.complete)
        ) {
            if (state.mode === 'paginated') {
                this._finalizePaginatedPagesForPublication(state, publishedPageCount);
            }
            const isFinalPublication = state.complete && publishedPageCount >= pageCount;
            if (isFinalPublication && state.publishedSignatures != null) {
                // The end of the layout (the fields, the stories, the borders, the notes) may change pages published
                // before: a consumer that copied them (the layout Worker) takes again every one that changed. The
                // pages are compared a few at a time after the end (checkRevisedPages), not all in this step.
                this._pendingRevisionChecks = { pages: state.ctx.skeleton.pages, entries: [...state.publishedSignatures] };
                state.revisedPageIndexes = [];
                state.publishedSignatures = undefined;
            }
            if (isFinalPublication) {
                this._lastCompleteSkeletonData = state.ctx.skeleton;
                this._recordCompletedDataModel();
                this._completedHeadingCollapseSignature = this._getHeadingCollapseSignature();
                this._completedPageCount = state.ctx.skeleton?.pages.length;
                this._completedReferencePages = state.ctx.fieldReferencePages;
                this._completedFieldState = state.fromMap ? undefined : getCompletedFieldState(state.fieldContext ?? state.ctx);
                this._pendingInvalidationAnchor = null;
            }
            this._skeletonData = isFinalPublication
                ? state.ctx.skeleton
                : !this._isolateIncrementalPublications && state.mode === 'paginated'
                    ? this._createSharedPublishablePartialSkeleton(state, publishedPageCount)
                    : this._createPublishablePartialSkeleton(state, publishedPageCount);
            if (isFinalPublication) {
                this._mapExtent = null;
            } else if (state.mode === 'paginated') {
                this._appendMapExtent(this._skeletonData);
            }
            this._publishedHeadingCollapseSignature = this._getHeadingCollapseSignature();
            this._paginationMetrics = state.ctx.paginationMetrics ?? null;
            this._dirty$.next(true);
            didPublish = true;
            didPublishAnchor = shouldPublishPriority;
            state.publicationRevision++;
            state.anchorPublished ||= shouldPublishPriority;
            if (!isFinalPublication && !this._isolateIncrementalPublications && state.mode === 'paginated') {
                // What the shared publication shows of the pages it publishes for the first time.
                state.publishedSignatures ??= new Map();
                for (let index = state.lastPublishedPageCount; index < publishedPageCount; index++) {
                    const page = state.ctx.skeleton.pages[index];
                    if (page != null && !state.publishedSignatures.has(index)) {
                        state.publishedSignatures.set(index, { page, signature: getPageContentSignature(page) });
                    }
                }
            }
            state.lastPublishedPageCount = state.mode === 'continuous'
                ? Math.min(1, publishedPageCount)
                : publishedPageCount;
            state.lastPublishedBlockCount = state.processedBlockCount;
        }

        const progress = this._getLayoutProgress(state, didPublish, didPublishAnchor);
        if (didPublish && state.revisedPageIndexes?.length) {
            progress.revisedPageIndexes = state.revisedPageIndexes;
            state.revisedPageIndexes = undefined;
        }
        this._layoutProgress$.next(progress);

        if (progress.complete || state.cancelled) {
            this._activeLayout = null;
        }

        return progress;
    }

    private _createPublishablePartialSkeleton(
        state: IIncrementalLayoutState,
        publishedPageCount: number
    ): IDocumentSkeletonCached {
        const source = state.ctx.skeleton;
        const previous = state.publicationBaseSkeleton;
        const preservesPreviousPagination =
            state.mode === 'paginated' &&
            state.priorityAnchor != null &&
            state.priorityPageIndex >= 0 &&
            previous != null;
        const stablePages = source.pages.slice(0, state.stablePageCount);
        // A first layout of a paginated document publishes again, with the copy it already made, a page that did not
        // change since: copying every page at every publication made the publications of the Mosaico of Golden Group
        // grow with its pages, 0.6 s each at its end. A page the layout changed again is copied again; the page that
        // is still laid out, and the one before it, whose borders a publication may finish, always are.
        const reuseCopies = state.mode === 'paginated' && !preservesPreviousPagination;
        const activePages = source.pages
            .slice(state.stablePageCount, Math.max(state.stablePageCount, publishedPageCount))
            .map((page, offset) => {
                const index = state.stablePageCount + offset;
                if (!reuseCopies) {
                    return clonePageFlowForPublish(page);
                }
                const signature = getPublishedPageSignature(page);
                const known = state.publishedPageCopies.get(page);
                if (known != null && known.signature === signature && index < state.lastPublishedPageCount - 1) {
                    return known.copy;
                }
                const copy = clonePageFlowForPublish(page);
                state.publishedPageCopies.set(page, { copy, signature });
                return copy;
            });
        const startIndex = stablePages.at(-1)?.ed ?? -1;

        updateBlockIndex(
            activePages,
            startIndex,
            state.ctx.docsConfig.documentCompatibilityPolicy
        );
        // Continuous sections are represented as same-number page fragments while
        // layout is in progress. Final layout merges them before publication; do
        // the same on cloned foreground pages so the temporary page list has the
        // same physical-page identity as the previous complete skeleton.
        mergeContinuousDuplicatePages(activePages, state.mode === 'continuous');
        if (state.mode === 'continuous') {
            // Inline objects otherwise appear only when the complete tail is finalized.
            // Position publication-owned copies without moving the active layout's objects.
            const paragraphConfigCache = new Map([...state.ctx.paragraphConfigCache].map(([segmentId, configs]) => [
                segmentId,
                new Map([...configs].map(([index, config]) => [index, config.paragraphInlineSkeDrawings?.size
                    ? {
                        ...config,
                        paragraphInlineSkeDrawings: new Map([...config.paragraphInlineSkeDrawings].map(([id, drawing]) => [id, { ...drawing }])),
                    }
                    : config])),
            ]));
            updateInlineDrawingCoordsAndBorder({ ...state.ctx, paragraphConfigCache }, activePages);
        }

        const flowPages = [...stablePages, ...activePages];
        const currentPriorityPageIndex = state.priorityAnchor == null
            ? -1
            : this._findBodyPageIndex(flowPages, state.priorityAnchor);
        const previousPriorityPage = previous?.pages[state.priorityPageIndex];
        let publishedFlowPages = flowPages;
        if (
            preservesPreviousPagination &&
            currentPriorityPageIndex >= 0 &&
            publishedPageCount <= state.priorityPageIndex + 1
        ) {
            // A spanning table can temporarily paginate into extra fragments while
            // foreground layout is advancing toward the edit anchor. Publishing
            // those fragments changes the physical page beneath the viewport even
            // though every fragment is before the edited page. Keep the previously
            // completed bridge pages and atomically replace only the physical page
            // that contains the anchor. Background layout can then reconcile the
            // complete tail without making the caret page jump in the meantime.
            // The bridge pages are those of the layout before that end before the edit: the page of a row of a table
            // that holds the edit and goes on to the page of the caret is laid out again, and so are the pages after it.
            const bridgeEnd = Math.min(this._getPublicationBridgeEnd(state, previous), currentPriorityPageIndex);
            const retainedBridgePages = previous.pages
                .slice(state.stablePageCount, bridgeEnd)
                .map(clonePageFlowForPublish);
            const laidPages = flowPages.slice(bridgeEnd, currentPriorityPageIndex + 1).map(clonePageFlowForPublish);
            const priorityPageStartIndex = retainedBridgePages.at(-1)?.ed ?? stablePages.at(-1)?.ed ?? -1;

            updateBlockIndex(
                laidPages,
                priorityPageStartIndex,
                state.ctx.docsConfig.documentCompatibilityPolicy
            );
            const priorityPage = laidPages[laidPages.length - 1];
            if (previousPriorityPage != null && laidPages.length === 1) {
                priorityPage.pageNumber = previousPriorityPage.pageNumber;
            }
            publishedFlowPages = [...stablePages, ...retainedBridgePages, ...laidPages];
        }
        const unpublishedPageStart = Math.max(state.priorityPageIndex + 1, publishedPageCount);
        const currentPriorityPage = publishedFlowPages[state.priorityPageIndex];
        const mutationDelta = state.invalidation == null ? 0 : state.invalidation.newEnd - state.invalidation.oldEnd;
        const canRetainInteractionPages =
            preservesPreviousPagination &&
            state.reason === 'edit' &&
            state.reuseUnaffectedTail === false &&
            state.invalidation != null &&
            previousPriorityPage != null &&
            currentPriorityPage != null &&
            hasReusablePaginatedTailBoundary(
                previousPriorityPage,
                currentPriorityPage,
                state.invalidation,
                state.allowMetadataOnlyStructuralTailReuse
            );
        // Main publishes the edited page immediately so text input paints in the
        // command turn. When that page exits with the same pagination geometry,
        // keep only the nearby previous pages on screen until Worker handoff.
        // This is bounded O(1) presentation reuse, not the O(document pages)
        // canonical tail reuse deliberately disabled for the input path.
        const interactionPageSources = previous?.pages.slice(
            unpublishedPageStart,
            Math.min(previous.pages.length, state.priorityPageIndex + INTERACTION_PAGE_WINDOW_SIZE)
        ) ?? [];
        const retainedInteractionPages = canRetainInteractionPages
            ? interactionPageSources
                .map((page) => {
                    const retainedPage = clonePageFlowForShift(page);
                    shiftPageCharacterOffsets(retainedPage, mutationDelta);
                    return retainedPage;
                })
            : [];
        // A wrap or paragraph split invalidates the next page's caret geometry,
        // but replacing its already-visible content with skeleton lines in the
        // input frame is unnecessarily disruptive. Keep a cloned, explicitly
        // non-interactive visual preview until Main or Worker publishes that page.
        const previewInteractionPages = !canRetainInteractionPages &&
            preservesPreviousPagination &&
            state.reason === 'edit' &&
            state.reuseUnaffectedTail === false &&
            state.invalidation != null
            ? interactionPageSources.map((page) => clonePageLayoutPreviewForPublish(page, mutationDelta))
            : [];
        const placeholderPages = preservesPreviousPagination
            ? previous.pages
                .slice(
                    unpublishedPageStart +
                    retainedInteractionPages.length +
                    previewInteractionPages.length
                )
                .map(clonePageLayoutPlaceholderForPublish)
            : [];
        const published: IDocumentSkeletonCached = {
            ...source,
            pages: [
                ...publishedFlowPages,
                ...retainedInteractionPages,
                ...previewInteractionPages,
                ...placeholderPages,
            ],
        };
        const publishedActivePages = publishedFlowPages.slice(stablePages.length);
        setPageParent([
            ...publishedActivePages,
            ...retainedInteractionPages,
            ...previewInteractionPages,
            ...placeholderPages,
        ], published);

        return published;
    }

    /**
     * Shows the document a map describes beyond what a layout published: the scroll extent and the page count of the
     * complete layout from its first page. A publication is a new page list, so appending to it changes no layout.
     */
    setLayoutMapExtent(map: IDocumentLayoutMap | null): void {
        this._mapExtent = map != null && map.pages.length > 0 ? map : null;
    }

    private _appendMapExtent(published: IDocumentSkeletonCached): void {
        const map = this._mapExtent;
        if (map == null || published.pages.length >= map.pages.length) {
            return;
        }
        const placeholders = map.pages
            .slice(published.pages.length)
            .map((entry) => createMapPlaceholderPage(entry, map.geometries[entry.geometry]));
        published.pages.push(...placeholders);
        setPageParent(placeholders, published);
    }

    private _createSharedPublishablePartialSkeleton(
        state: IIncrementalLayoutState,
        publishedPageCount: number
    ): IDocumentSkeletonCached {
        const source = state.ctx.skeleton;
        const previous = state.publicationBaseSkeleton;
        let publishedPages = source.pages.slice(0, publishedPageCount);
        if (
            state.priorityAnchor == null ||
            state.priorityPageIndex < 0 ||
            previous == null
        ) {
            return { ...source, pages: publishedPages };
        }
        const currentPriorityPageIndex = this._findBodyPageIndex(
            source.pages,
            state.priorityAnchor
        );
        if (
            currentPriorityPageIndex >= 0 &&
            publishedPageCount <= state.priorityPageIndex + 1
        ) {
            const priorityPage = source.pages[currentPriorityPageIndex];
            const previousPriorityPage = previous.pages[state.priorityPageIndex];
            // the pages of the layout before up to the first that does not end before the edit (_getPublicationBridgeEnd)
            const bridgeEnd = Math.min(this._getPublicationBridgeEnd(state, previous), currentPriorityPageIndex);
            publishedPages = [
                ...source.pages.slice(0, state.stablePageCount),
                ...previous.pages.slice(state.stablePageCount, bridgeEnd),
                ...source.pages.slice(bridgeEnd, currentPriorityPageIndex),
                previousPriorityPage == null || bridgeEnd < currentPriorityPageIndex
                    ? priorityPage
                    : { ...priorityPage, pageNumber: previousPriorityPage.pageNumber },
            ];
        }
        publishedPages.push(...previous.pages
            .slice(Math.max(state.priorityPageIndex + 1, publishedPageCount))
            .map(clonePageLayoutPlaceholderForPublish));
        return {
            ...source,
            pages: publishedPages,
        };
    }

    /**
     * Where the pages of the layout before that a publication shows in front of the page of the caret end: at the first
     * of them that does not end before the edit. The page of the caret can be a later page than the one whose offsets
     * hold the edit: a row of a table that goes on to the next page has its offsets on the page it begins on, and the
     * caret on the page its text goes on to. That page of the layout before shows the row before the edit.
     */
    private _getPublicationBridgeEnd(state: IIncrementalLayoutState, previous: IDocumentSkeletonCached): number {
        const editStart = state.invalidation?.oldStart;
        if (editStart == null) {
            return state.priorityPageIndex;
        }
        let index = state.stablePageCount;
        while (index < state.priorityPageIndex && previous.pages[index].ed < editStart) {
            index++;
        }
        return index;
    }

    /** Why the last layout of an edit in a table did not start at the row of the edit (_findEditRowStart); for the benches. */
    private _editStartRefusal: string | null = null;

    getEditStartRefusal(): string | null {
        return this._editStartRefusal;
    }

    private _findPublishablePriorityPageIndex(state: IIncrementalLayoutState): number {
        const anchor = state.priorityAnchor;
        if (anchor == null) {
            return -1;
        }

        const directPageIndex = this._findBodyPageIndex(state.ctx.skeleton.pages, anchor);
        if (directPageIndex >= 0 || state.mode !== 'paginated') {
            return directPageIndex;
        }

        // Continuation pages keep block-relative indexes until publication. Resolve
        // the post-edit caret against finalized clones so an edit that moves it to
        // an adjacent page publishes that page, without exposing unrelated tail
        // pages or mutating the active layout session prematurely.
        const stablePages = state.ctx.skeleton.pages.slice(0, state.stablePageCount);
        const activePages = state.ctx.skeleton.pages
            .slice(state.stablePageCount)
            .map(clonePageFlowForPublish);
        updateBlockIndex(
            activePages,
            stablePages.at(-1)?.ed ?? -1,
            state.ctx.docsConfig.documentCompatibilityPolicy
        );
        return this._findBodyPageIndex([...stablePages, ...activePages], anchor);
    }

    private _finalizePaginatedPagesForPublication(
        state: IIncrementalLayoutState,
        publishedPageCount: number
    ): void {
        const { ctx } = state;
        const endPageIndex = state.reusedTail
            ? Math.min(publishedPageCount, state.priorityPageIndex + 1)
            : publishedPageCount;
        const pages = ctx.skeleton.pages.slice(state.finalizedPageCount, endPageIndex);
        if (pages.length > 0) {
            const startIndex = ctx.skeleton.pages[state.finalizedPageCount - 1]?.ed ?? -1;
            updateBlockIndex(pages, startIndex, ctx.docsConfig.documentCompatibilityPolicy);
            updateInlineDrawingCoordsAndBorder(ctx, pages);
            // the borders join those of the last line before the pages, over pages of a table that hold no line
            const previousPageIndex = state.finalizedPageCount > 0
                ? getParagraphBorderNeighbourIndex(ctx.skeleton.pages, state.finalizedPageCount)
                : -1;
            const installCopy = (sourcePage: IDocumentSkeletonPage, previousPage: IDocumentSkeletonPage) => {
                previousPage.parent = ctx.skeleton;
                ctx.skeleton.pages[previousPageIndex] = previousPage;
                // the copy is the page of the document: the stories it was created with are its own
                const creation = getStoryPageCreation(sourcePage);
                if (creation != null) {
                    creation.page = previousPage;
                    setStoryPageCreation(previousPage, creation);
                }
            };
            const borderPages = (previousPage: IDocumentSkeletonPage | null) => [
                ...(previousPage == null ? [] : [previousPage]),
                ...ctx.skeleton.pages.slice(Math.max(0, previousPageIndex + 1), Math.min(ctx.skeleton.pages.length, endPageIndex + 1)),
            ];
            const sourcePage = previousPageIndex >= 0 ? ctx.skeleton.pages[previousPageIndex] : null;
            if (sourcePage != null && previousPageIndex < state.stablePageCount && previousPageIndex < state.finalizedPageCount - 1) {
                // a page of the layout before, pages before: kept unless the borders of its lines change, as the last
                // line before the pages takes those of the box it ends
                const previousPage = clonePageFlowForPublish(sourcePage);
                updateParagraphBorders(ctx, borderPages(previousPage), pages);
                if (!hasSameLineBorders(sourcePage, previousPage)) {
                    installCopy(sourcePage, previousPage);
                }
            } else {
                let previousPage = sourcePage;
                if (sourcePage != null && previousPageIndex < state.stablePageCount) {
                    previousPage = clonePageFlowForPublish(sourcePage);
                    installCopy(sourcePage, previousPage);
                }
                updateParagraphBorders(ctx, borderPages(previousPage), pages);
            }
        }
        if (state.complete && publishedPageCount >= ctx.skeleton.pages.length) {
            updateParagraphBorders(ctx, ctx.skeleton.pages);
        }
        state.finalizedPageCount = state.reusedTail
            ? publishedPageCount
            : Math.max(state.finalizedPageCount, endPageIndex);
    }

    getLayoutProgress(): Nullable<IDocumentLayoutProgress> {
        return this._activeLayout == null
            ? this._externalLayoutProgress
            : this._getLayoutProgress(this._activeLayout);
    }

    /**
     * Opens a presentation barrier before an external executor starts layout.
     * The Main interaction snapshot remains authoritative inside its protected
     * page or block range while the external executor publishes a newer tail.
     */
    beginExternalLayout(options: {
        reason: DocumentLayoutReason;
        protectedRange?: IDocumentLayoutProtectedRange;
    }): void {
        this.cancelIncrementalLayout();
        // the executor publishes the extent of the document from now on (the map, when it has one)
        this._mapExtent = null;
        const pages = this._skeletonData?.pages ?? [];
        const protectedRange = options.protectedRange;
        const protectedPageRange: IDocumentLayoutProtectedPageRange | undefined = protectedRange?.mode === 'paginated'
            ? protectedRange
            : undefined;
        if (protectedPageRange == null) {
            this._externalProtectedPages = null;
        } else {
            const protectedPages = new Map<number, {
                page: IDocumentSkeletonPage;
                checkpoint: string;
                content: string;
            }>();
            for (
                let pageIndex = protectedPageRange.startPageIndex;
                pageIndex <= protectedPageRange.endPageIndex;
                pageIndex++
            ) {
                const page = pages[pageIndex];
                if (page == null || page.isLayoutPlaceholder || page.isMaterializationPlaceholder) {
                    continue;
                }
                protectedPages.set(pageIndex, {
                    page,
                    checkpoint: serializePaginatedContinuationCheckpoint(serializeDocumentSkeletonPage(page)),
                    content: JSON.stringify(serializeDocumentSkeletonPage(page, true)),
                });
            }
            this._externalProtectedPages = {
                range: protectedPageRange,
                pages: protectedPages,
                divergenceStartPageIndex: null,
                pendingPages: new Map(),
                publishedPageIndexes: new Set(),
            };
        }
        this._externalProtectedContinuousLayout = protectedRange?.mode === 'continuous'
            ? {
                range: protectedRange,
                pendingPublications: [],
            }
            : null;
        const dataModel = this.getViewModel().getDataModel();
        const mode: DocumentLayoutMode = dataModel.documentStyle.documentFlavor === DocumentFlavor.MODERN
            ? 'continuous'
            : 'paginated';
        const totalBlockCount = this._getTopLevelBlocks(this.getViewModel().getChildren()).length;
        const firstPage = pages[0];
        this._externalLayoutProgress = {
            generation: ++this._layoutGeneration,
            publicationRevision: 0,
            didPublish: false,
            didPublishAnchor: false,
            // Retained geometry preserves the viewport, not progress for this new layout.
            publishedPageCount: 0,
            reason: options.reason,
            mode,
            complete: false,
            cancelled: false,
            anchorReady: false,
            laidOutThrough: -1,
            stableLaidOutThrough: -1,
            pageCount: pages.length,
            processedBlockCount: 0,
            totalBlockCount,
            estimatedPageCount: pages.length,
            estimatedHeight: mode === 'continuous'
                ? firstPage?.height ?? 0
                : pages.length * ((firstPage?.pageHeight ?? firstPage?.height ?? 0) + 14),
            elapsedTime: 0,
            maxBlockDuration: 0,
            interactionWindowComplete: false,
        };
        this._layoutProgress$.next(this._externalLayoutProgress);
    }

    cancelExternalLayout(): void {
        this._externalLayoutProgress = null;
        this._externalProtectedPages = null;
        this._externalProtectedContinuousLayout = null;
    }

    /**
     * Whether this skeleton owns a fully finalized layout that can be used as
     * stable geometry while a later incremental generation is still running.
     */
    /**
     * Drops every layout the skeleton holds (what it shows, the last complete layout, what its incremental or external
     * layout kept), before a calculate() that lays the document out again whole: the old layout and the new one are
     * then never in memory together. Nothing may draw it before that calculate().
     */
    releaseLayout(): void {
        this.cancelIncrementalLayout();
        this._mapLayout = null;
        this._mapExtent = null;
        this._externalLayoutProgress = null;
        this._externalProtectedPages = null;
        this._externalProtectedContinuousLayout = null;
        this._skeletonData = null;
        this._lastCompleteSkeletonData = null;
        this._completedReferencePages = undefined;
        this._completedFieldState = undefined;
        this._pendingRevisionChecks = null;
        this.makeDirty(true);
    }

    hasCompleteLayout(): boolean {
        return this._lastCompleteSkeletonData != null;
    }

    getSkeletonData() {
        return this._getTextEchoView() ?? this._skeletonData;
    }

    /**
     * The echo of a character typed or deleted in a table cell (text-echo.ts): the cell laid out again from the model
     * after the edit and shown, with the caret, in place of the cell of the page until the layout of the edit publishes
     * the page. Only a drawing: the layout and the publications keep the pages they had. Returns why there is none.
     */
    echoTextEdit(invalidation: IDocumentLayoutInvalidation): { applied: boolean; reason: string } {
        const refuse = (reason: string) => ({ applied: false, reason });
        const data = this._skeletonData;
        if (data == null || this.getViewModel().getDataModel().documentStyle.documentFlavor === DocumentFlavor.MODERN) {
            return refuse('no paginated layout');
        }
        const { oldStart, oldEnd, newEnd } = invalidation;
        const inserted = oldStart === oldEnd && newEnd - oldStart === 1;
        const deleted = newEnd === oldStart && oldEnd - oldStart === 1;
        if (!inserted && !deleted) {
            return refuse('not one character');
        }
        const delta = inserted ? 1 : -1;
        const viewModel = this.getViewModel();
        const dataStream = viewModel.getDataModel().getBody()?.dataStream ?? '';
        if (inserted && !isEchoCharacter(dataStream[oldStart])) {
            return refuse('not a character of text');
        }
        const echo = this._getTextEchoView() != null ? this._textEcho : null;
        const shown = echo?.view.pages ?? data.pages;
        const fragments = findTextEchoCell(shown, oldStart);
        if (fragments == null) {
            return refuse('not in a cell of a table of the body laid out on the page');
        }
        if (fragments.some((fragment) => fragment.cell.skeTables.size > 0 || fragment.cell.skeDrawings.size > 0 || fragment.cell.skeColumnGroups.size > 0)) {
            return refuse('a cell with tables or drawings');
        }
        if (deleted) {
            const found = fragments.map((fragment) => findTextEchoGlyph(fragment.cell, oldStart)).find((hit) => hit != null);
            if (found == null || !isEchoCharacter(found.glyph.content) || found.glyph.count !== 1) {
                return refuse('not a character of text');
            }
        }
        const { table, row, column } = fragments[0];
        const sections = viewModel.getChildren();
        const sectionIndex = sections.findIndex((section) => section.startIndex <= table.st && table.st <= section.endIndex);
        const tableNode = sections[sectionIndex]?.children
            .map((block) => block.children[0])
            .find((child) => child?.nodeType === DataStreamTreeNodeType.TABLE && child.startIndex <= oldStart && oldStart <= child.endIndex);
        const cellNode = tableNode?.children[row.index]?.children[column];
        const cellSection = cellNode?.children[0];
        if (cellNode == null || cellSection == null || !(cellNode.startIndex <= oldStart && oldStart <= cellNode.endIndex)) {
            return refuse('no cell in the model');
        }
        if (cellSection.children.some((block) => block.nodeType !== DataStreamTreeNodeType.PARAGRAPH ||
            block.children.some((child) => child.nodeType === DataStreamTreeNodeType.TABLE))) {
            return refuse('a cell with tables');
        }
        const paragraph = cellSection.children.find((block) => block.startIndex <= oldStart && oldStart <= block.endIndex);
        if (paragraph == null || (deleted && paragraph.endIndex < oldStart)) {
            return refuse('no paragraph');
        }
        const t0 = performance.now();
        const ctx = this._prepareLayoutContext();
        const sectionBreakConfig = prepareSectionBreakConfig(ctx, sectionIndex);
        if ((table.tableSource as { wordAutoFit?: unknown }).wordAutoFit != null) {
            // an autofit table of Word divides its columns by their content: an edit can move every column, and the
            // echo lays out one cell
            const source = viewModel.getTableByStartIndex(tableNode!.startIndex)?.tableSource;
            const fitted = source == null ? null : resolveTableForLayout(ctx, shown[fragments[0].pageIndex], viewModel, tableNode!, sectionBreakConfig, source);
            const widths = (columns: ITable['tableColumns'] | undefined) => (columns ?? []).map((column) => column.size.width.v);
            const before = widths(table.tableSource.tableColumns);
            const after = widths(fitted?.tableColumns);
            if (after.length !== before.length || after.some((width, index) => width !== before[index])) {
                return refuse('columns of an autofit table');
            }
        }
        const t1 = performance.now();
        const before = paragraph.endIndex - delta;
        const position = cellSection.children.indexOf(paragraph);
        const holding = fragments.map((fragment) => paragraphLines(fragment.cell, before).length > 0);
        const part = holding.indexOf(true);
        const alone = part >= 0 && part === holding.lastIndexOf(true) && position < cellSection.children.length - 1;
        if (alone) {
            // the paragraph alone, after the lines of the cell before it on its part, when it is on one part and is not
            // the last of the cell (whose spacing the cell finishes)
            const fragment = fragments[part];
            const scratch = clonePageFlowForShift(fragment.cell);
            if (part === fragments.length - 1) {
                scratch.pageHeight = Number.POSITIVE_INFINITY;
            }
            rollbackSectionPages(before, [scratch]);
            const label = paragraphLines(fragment.cell, before)[0]?.divides[0]?.glyphGroup.find((glyph) => glyph.glyphType === GlyphType.LIST);
            if (label != null) {
                // the label the list gave the paragraph where the page shows it: the paragraphs before it are not laid
                // out again
                ctx.bulletSymbols = new Map([[paragraph.endIndex, label.content]]);
            }
            let laid: IDocumentSkeletonPage[] | null = null;
            try {
                laid = layoutCellParagraphAgain(
                    ctx,
                    viewModel,
                    cellNode,
                    sectionBreakConfig,
                    table.tableSource,
                    row.index,
                    column,
                    scratch,
                    position,
                    part === 0 ? cellNode.startIndex : fragments[part - 1].cell.ed
                );
            } catch {
                laid = null;
            }
            const t2p = performance.now();
            // a paragraph that goes on another part is laid out with its cell (below)
            const lines = laid != null && laid.length === 1 ? paragraphLines(laid[0], paragraph.endIndex) : null;
            if (lines != null) {
                const shownLines = paragraphLines(fragment.cell, before);
                const reason = compareTextEchoParagraph(shownLines, lines);
                if (reason != null) {
                    return refuse(reason);
                }
                adoptTextEchoParagraphGeometry(shownLines, lines);
                const t3p = performance.now();
                const copy = clonePageFlowForShift(shown[fragment.pageIndex]);
                shiftTextEchoOffsets(copy, oldStart, delta);
                const copyCell = copy.skeTables.get(fragment.table.tableId)?.rows.find((candidate) => candidate.index === row.index)?.cells[column];
                if (copyCell == null || !replaceTextEchoParagraph(copyCell, paragraph.endIndex, lines)) {
                    return refuse('a page of the cell');
                }
                const next = new Map(echo?.pages ?? []);
                next.set(fragment.pageIndex, { base: data.pages[fragment.pageIndex], echo: copy });
                // the other parts of the cell keep the offsets of the page shown before the edit: those after it move
                for (const other of fragments) {
                    if (other.pageIndex === fragment.pageIndex || other.pageIndex < fragment.pageIndex) {
                        continue;
                    }
                    const moved = clonePageFlowForShift(shown[other.pageIndex]);
                    shiftTextEchoOffsets(moved, oldStart, delta);
                    next.set(other.pageIndex, { base: data.pages[other.pageIndex], echo: moved });
                }
                this._setTextEcho(data, next);
                this._lastTextEchoTiming = { context: t1 - t0, paragraph: t2p - t1, compare: t3p - t2p, pages: performance.now() - t3p };
                return { applied: true, reason: '' };
            }
        }
        // the room of each part but the last, as the table gave it; the last part ends where its lines end, and was
        // laid out with the room of its page, which the lines do not reach (the edit keeps their room)
        const heights = fragments.map((fragment, part) => (part === fragments.length - 1 ? Number.POSITIVE_INFINITY : fragment.cell.pageHeight));
        // the context the paragraph alone wrote into is not the one of the cell
        const cellContext = alone ? this._prepareLayoutContext() : ctx;
        // the lists of the cell keep the labels the page shows: a list may begin before the cell
        const shift = (offset: number) => (offset > oldStart || (deleted && offset === oldStart + 1) ? offset + delta : offset);
        const symbols = new Map<number, string>();
        for (const fragment of fragments) {
            listLabels(fragment.cell, shift, symbols);
        }
        cellContext.bulletSymbols = symbols;
        let pages: IDocumentSkeletonPage[];
        try {
            pages = createSkeletonCellPages(
                cellContext,
                viewModel,
                cellNode,
                alone ? prepareSectionBreakConfig(cellContext, sectionIndex) : sectionBreakConfig,
                table.tableSource,
                row.index,
                column,
                heights[0],
                heights[heights.length - 1],
                heights
            );
        } catch {
            return refuse('the cell could not be laid out');
        }
        const t2 = performance.now();
        const reason = compareTextEchoCell(
            fragments.map((fragment) => fragment.cell),
            pages,
            { before: paragraph.endIndex - delta, after: paragraph.endIndex },
            shift
        );
        const t3 = performance.now();
        if (reason != null) {
            return refuse(reason);
        }
        adoptTextEchoCellGeometry(fragments.map((fragment) => fragment.cell), pages, { before: paragraph.endIndex - delta, after: paragraph.endIndex });
        // the pages that show the cell, each a copy of the page shown with the cell laid out again in it
        const next = new Map<number, { base: IDocumentSkeletonPage; echo: IDocumentSkeletonPage }>();
        fragments.forEach((fragment, part) => {
            const base = data.pages[fragment.pageIndex];
            const copy = clonePageFlowForShift(shown[fragment.pageIndex]);
            shiftTextEchoOffsets(copy, oldStart, delta);
            const copyTable = copy.skeTables.get(fragment.table.tableId);
            const copyRow = copyTable?.rows.find((candidate) => candidate.index === fragment.row.index);
            const copyCell = copyRow?.cells[column];
            if (copyCell == null) {
                return;
            }
            const laid = pages[part];
            // the columns keep whether the table found them full: the table, not the cell, decides it for a part
            laid.sections.forEach((section, sectionIndex) => section.columns.forEach((laidColumn, columnIndex) => {
                laidColumn.isFull = copyCell.sections[sectionIndex].columns[columnIndex].isFull;
            }));
            copyCell.sections = laid.sections;
            for (const section of copyCell.sections) {
                section.parent = copyCell;
            }
            copyCell.st = laid.st;
            copyCell.ed = laid.ed;
            next.set(fragment.pageIndex, { base, echo: copy });
        });
        if (next.size !== fragments.length) {
            return refuse('a page of the cell');
        }
        for (const [index, page] of echo?.pages ?? []) {
            if (!next.has(index)) {
                next.set(index, page);
            }
        }
        this._setTextEcho(data, next);
        this._lastTextEchoTiming = { context: t1 - t0, cell: t2 - t1, compare: t3 - t2, pages: performance.now() - t3 };
        return { applied: true, reason: '' };
    }

    /** Whether a page shows an echo (echoTextEdit) instead of the page of the layout. */
    hasTextEcho(): boolean {
        return this._getTextEchoView() != null;
    }

    /** How long the parts of the last echo took (ms): the context of the layout, the cell, the comparison, the pages. */
    private _lastTextEchoTiming: Nullable<Record<string, number>> = null;

    private _textEcho: Nullable<{
        base: IDocumentSkeletonCached;
        pages: Map<number, { base: IDocumentSkeletonPage; echo: IDocumentSkeletonPage }>;
        view: IDocumentSkeletonCached;
    }> = null;

    private _setTextEcho(
        base: IDocumentSkeletonCached,
        pages: Map<number, { base: IDocumentSkeletonPage; echo: IDocumentSkeletonPage }>
    ): void {
        const view = new Proxy(base, {
            get: (target, key) => (key === 'pages' ? viewPages : Reflect.get(target, key)),
        });
        const viewPages = new Proxy(base.pages, {
            get: (target, key, receiver) => {
                if (typeof key === 'string') {
                    const index = Number(key);
                    const page = Number.isInteger(index) ? pages.get(index) : undefined;
                    if (page != null) {
                        return page.echo;
                    }
                }
                return Reflect.get(target, key, receiver);
            },
        });
        this._textEcho = { base, pages, view };
    }

    /** The data of the pages with the echo, while every page it replaces is still the page of the layout. */
    private _getTextEchoView(): Nullable<IDocumentSkeletonCached> {
        const echo = this._textEcho;
        if (echo == null) {
            return null;
        }
        const data = this._skeletonData;
        let valid = data === echo.base;
        for (const [index, page] of echo.pages) {
            if (!valid) {
                break;
            }
            valid = data!.pages[index] === page.base;
        }
        if (!valid) {
            this._textEcho = null;
            return null;
        }
        return echo.view;
    }

    /** Invalidate measurements captured before the requested fonts finished loading. */
    invalidateFontMetrics(fontStyles: readonly string[]): void {
        for (const fontStyle of new Set(fontStyles)) {
            FontCache.clearFontMeasureCache(fontStyle);
        }
        this.makeDirty(true);
    }

    /**
     * Refreshes Custom Block viewport-only metrics without rebuilding document flow.
     * Pure presentation metrics are published as one batch. Flow metrics are only
     * replaced for compatible drawings; incompatible drawings retain their stable
     * flow geometry while callers schedule a normal layout generation.
     */
    refreshCustomBlockPresentationViewports(): IDocumentCustomBlockPresentationRefreshResult {
        const skeletonData = this._skeletonData;
        if (skeletonData == null) {
            return { didRefresh: false, requiresLayout: false };
        }

        const unitId = this._docViewModel.getDataModel().getUnitId();
        const updates: Array<{
            drawing: IDocumentSkeletonDrawing;
            flowCompatible: boolean;
            viewport: IDocsCustomBlockRenderViewport;
        }> = [];
        let requiresLayout = false;

        for (const page of skeletonData.pages) {
            if (page.isLayoutPlaceholder || page.isMaterializationPlaceholder) {
                continue;
            }

            for (const drawing of page.skeDrawings.values()) {
                if (drawing.customBlockRenderViewport == null) {
                    continue;
                }

                const fallbackWidth = drawing.drawingOrigin.docTransform.size.width ?? drawing.width;
                const fallbackHeight = drawing.drawingOrigin.docTransform.size.height ?? drawing.height;
                const viewport = getDocsCustomBlockRenderViewport(unitId, drawing.drawingId, {
                    blockLeft: drawing.aLeft,
                    fallbackHeight,
                    fallbackWidth,
                    pageMarginLeft: page.marginLeft,
                    pageMarginRight: page.marginRight,
                    pageWidth: page.pageWidth,
                });
                if (viewport == null) {
                    continue;
                }
                const flowCompatible = isSameLayoutMetric(viewport.width, drawing.width) &&
                    isSameLayoutMetric(viewport.height, drawing.height);
                requiresLayout ||= !flowCompatible;
                updates.push({ drawing, flowCompatible, viewport });
            }
        }

        for (const { drawing, flowCompatible, viewport } of updates) {
            const currentViewport = drawing.customBlockRenderViewport;
            drawing.customBlockRenderViewport = {
                bleedLeft: viewport.bleedLeft,
                bleedWidth: viewport.bleedWidth,
                contentHeight: flowCompatible ? viewport.contentHeight : currentViewport?.contentHeight,
                contentWidth: flowCompatible ? viewport.contentWidth : currentViewport?.contentWidth,
                height: flowCompatible ? viewport.height : currentViewport?.height,
                pageContentWidth: flowCompatible ? viewport.pageContentWidth : currentViewport?.pageContentWidth,
                viewScale: viewport.viewScale,
                viewportHeight: viewport.viewportHeight,
            };
        }
        if (updates.length > 0) {
            this._dirty$.next(true);
        }

        return { didRefresh: updates.length > 0, requiresLayout };
    }

    applyLayoutPublication(
        publication: IDocumentLayoutGeometryPublication,
        progress: IDocumentLayoutProgress,
        materializedPageRange?: IDocumentLayoutPageRange
    ): IDocumentLayoutApplyResult {
        const skeletonData: IDocumentSkeletonCached = this._skeletonData ?? {
            pages: [],
            left: publication.left,
            top: publication.top,
            st: publication.st,
            ...(publication.ed == null ? {} : { ed: publication.ed }),
            skeHeaders: new Map(),
            skeFooters: new Map(),
        };
        const protectedContinuousLayout = publication.kind === 'block'
            ? this._externalProtectedContinuousLayout
            : null;
        if (publication.kind === 'block' && protectedContinuousLayout != null) {
            // Flow patches are deltas, but embedded objects are a full snapshot
            // on every publication. Retaining every table snapshot while Main's
            // interaction window is protected grows quadratically with layout
            // progress. Only the final snapshot is needed when replaying deltas.
            protectedContinuousLayout.pendingPublications.push(progress.complete
                ? publication
                : {
                    ...publication,
                    block: {
                        ...publication.block,
                        skeTables: [],
                        skeDrawings: [],
                        skeColumnGroups: [],
                    },
                });
        }
        const commitsProtectedContinuousLayout = progress.complete && protectedContinuousLayout != null;
        const publicationToApply = publication.kind === 'block' && protectedContinuousLayout != null && !commitsProtectedContinuousLayout
            ? this._resolveProtectedContinuousPublication(skeletonData, publication, protectedContinuousLayout.range.endOffset)
            : publication;

        if (publicationToApply == null) {
            if (progress.complete) {
                setPageParent(skeletonData.pages, skeletonData);
                this._lastCompleteSkeletonData = skeletonData;
                this._recordCompletedDataModel();
                this._completedHeadingCollapseSignature = this._getHeadingCollapseSignature();
                this._completedPageCount = skeletonData?.pages.length;
                this._pendingInvalidationAnchor = null;
                this._externalProtectedContinuousLayout = null;
            }
            this._externalLayoutProgress = progress.complete ? null : progress;
            this._layoutProgress$.next(progress);
            return { didReplaceProtectedPages: false };
        }

        skeletonData.left = publicationToApply.left;
        skeletonData.top = publicationToApply.top;
        skeletonData.st = publicationToApply.st;
        if (publicationToApply.ed == null) {
            delete skeletonData.ed;
        } else {
            skeletonData.ed = publicationToApply.ed;
        }
        if (publicationToApply.kind === 'block') {
            const publications = commitsProtectedContinuousLayout
                ? protectedContinuousLayout.pendingPublications
                : [publicationToApply];
            for (const pendingPublication of publications) {
                this._applyExternalLayoutResources(skeletonData, pendingPublication.resources);
                applyDocumentSkeletonContinuousBlock(
                    skeletonData,
                    pendingPublication.block,
                    this._docViewModel.getSnapshot()
                );
            }
        } else {
            this._applyExternalLayoutResources(skeletonData, publicationToApply.resources);
            for (const pagePublication of publicationToApply.pages) {
                const protectedPages = this._externalProtectedPages;
                const protectedPage = protectedPages?.pages.get(pagePublication.pageIndex);
                protectedPages?.publishedPageIndexes.add(pagePublication.pageIndex);
                // Reuse the Main page object only when the complete page geometry is
                // continuation-compatible. A divergent page inside the interaction
                // window stays behind the presentation barrier, while canonical pages
                // beyond that window remain independent and can publish progressively.
                // Completion replaces only the protected divergent pages atomically.
                if (pagePublication.page.isMaterializationPlaceholder === true) {
                    // A page the executor sent without its flow, as the presentation does not show it: a protected
                    // page keeps what Main laid out, another becomes a placeholder, laid out when it is asked for.
                    if (protectedPage == null) {
                        skeletonData.pages[pagePublication.pageIndex] = hydrateDocumentSkeletonPageMaterializationPlaceholder(
                            pagePublication.page,
                            skeletonData
                        );
                    } else {
                        skeletonData.pages[pagePublication.pageIndex] = protectedPage.page;
                    }
                } else if (protectedPage != null && protectedPages != null) {
                    skeletonData.pages[pagePublication.pageIndex] = protectedPage.page;
                    if (
                        protectedPage.checkpoint !==
                        serializePaginatedContinuationCheckpoint(pagePublication.page)
                    ) {
                        const hydratedPage = hydrateDocumentSkeletonPage(
                            pagePublication.page,
                            skeletonData,
                            this._docViewModel.getSnapshot()
                        );
                        protectedPages.divergenceStartPageIndex = Math.min(
                            protectedPages.divergenceStartPageIndex ?? pagePublication.pageIndex,
                            pagePublication.pageIndex
                        );
                        protectedPages.pendingPages.set(pagePublication.pageIndex, hydratedPage);
                    } else if (protectedPage.content !== JSON.stringify(pagePublication.page)) {
                        // The same geometry with other text, such as the page numbers of a table of contents that the
                        // executor resolved once it laid out the pages they point to: the page stays behind the
                        // presentation barrier and is replaced when the layout completes.
                        protectedPages.pendingPages.set(
                            pagePublication.pageIndex,
                            hydrateDocumentSkeletonPage(pagePublication.page, skeletonData, this._docViewModel.getSnapshot())
                        );
                    } else {
                        protectedPages.pendingPages.delete(pagePublication.pageIndex);
                    }
                } else if (
                    materializedPageRange == null ||
                    (
                        pagePublication.pageIndex >= materializedPageRange.startPageIndex &&
                        pagePublication.pageIndex <= materializedPageRange.endPageIndex
                    )
                ) {
                    skeletonData.pages[pagePublication.pageIndex] = hydrateDocumentSkeletonPage(
                        pagePublication.page,
                        skeletonData,
                        this._docViewModel.getSnapshot()
                    );
                } else {
                    skeletonData.pages[pagePublication.pageIndex] = hydrateDocumentSkeletonPageMaterializationPlaceholder(
                        pagePublication.page,
                        skeletonData
                    );
                }
            }
            if (materializedPageRange != null) {
                this._compactMaterializedPages(skeletonData, materializedPageRange);
            }
        }
        if (publicationToApply.kind === 'page' && progress.didPublishAnchor && !progress.complete) {
            const placeholderPages: IDocumentSkeletonPage[] = [];
            for (let pageIndex = progress.publishedPageCount; pageIndex < skeletonData.pages.length; pageIndex++) {
                const currentPage = skeletonData.pages[pageIndex];
                if (currentPage == null || currentPage.isLayoutPlaceholder) {
                    continue;
                }
                const protectedRange = this._externalProtectedPages?.range;
                if (
                    protectedRange != null &&
                    pageIndex >= protectedRange.startPageIndex &&
                    pageIndex <= protectedRange.endPageIndex
                ) {
                    continue;
                }

                const placeholderPage = clonePageLayoutPlaceholderForPublish(currentPage);
                skeletonData.pages[pageIndex] = placeholderPage;
                placeholderPages.push(placeholderPage);
            }
            setPageParent(placeholderPages, skeletonData);
        }
        const protectedPages = this._externalProtectedPages;
        const didReplaceProtectedPages = progress.complete && (
            protectedPages?.divergenceStartPageIndex != null ||
            (protectedPages?.pendingPages.size ?? 0) > 0 ||
            (commitsProtectedContinuousLayout && protectedContinuousLayout.pendingPublications.length > 0)
        );
        if (progress.complete) {
            if (protectedPages?.divergenceStartPageIndex != null) {
                for (
                    let pageIndex = protectedPages.divergenceStartPageIndex;
                    pageIndex < progress.pageCount;
                    pageIndex++
                ) {
                    const pendingPage = protectedPages.pendingPages.get(pageIndex);
                    if (pendingPage == null) {
                        if (!protectedPages.publishedPageIndexes.has(pageIndex)) {
                            throw new Error(
                                `Paginated layout Worker completed without publishing page ${pageIndex} after a divergent Main boundary.`
                            );
                        }
                        continue;
                    }
                    skeletonData.pages[pageIndex] = pendingPage;
                }
            }
            // the protected pages whose text changed in the same geometry, before the divergent boundary
            for (const [pageIndex, pendingPage] of protectedPages?.pendingPages ?? []) {
                if (pageIndex < progress.pageCount) {
                    skeletonData.pages[pageIndex] = pendingPage;
                }
            }
            skeletonData.pages.length = progress.pageCount;
            if (publicationToApply.resources.skeListLevel != null) {
                skeletonData.skeListLevel = new Map(
                    publicationToApply.resources.skeListLevel.map(([listId, levels]) => [
                        listId,
                        Array.from(
                            levels,
                            (level) => (level ?? []).map(({ bullet, paragraph }) => ({ bullet, paragraph }))
                        ),
                    ])
                );
            }
            if (publicationToApply.resources.drawingAnchor != null) {
                skeletonData.drawingAnchor = hydrateDrawingAnchors(
                    publicationToApply.resources.drawingAnchor
                );
            }
            setPageParent(skeletonData.pages, skeletonData);
            this._lastCompleteSkeletonData = skeletonData;
            this._recordCompletedDataModel();
            this._completedHeadingCollapseSignature = this._getHeadingCollapseSignature();
            this._completedPageCount = skeletonData?.pages.length;
            this._pendingInvalidationAnchor = null;
            this._externalProtectedPages = null;
            this._externalProtectedContinuousLayout = null;
        }

        this._skeletonData = skeletonData;
        this._externalLayoutProgress = progress.complete ? null : progress;
        this._publishedHeadingCollapseSignature = this._getHeadingCollapseSignature();
        this._dirty$.next(true);
        this._layoutProgress$.next(progress);
        return { didReplaceProtectedPages };
    }

    applyLayoutPagePublication(
        publication: IDocumentLayoutPagePublication,
        materializedPageRange: IDocumentLayoutPageRange
    ): boolean {
        const skeletonData = this._skeletonData;
        if (skeletonData == null || publication.pageIndex >= skeletonData.pages.length) {
            return false;
        }

        if (publication.stories != null) {
            // the header and footer the page is drawn with, laid out for it
            this._applyExternalLayoutResources(skeletonData, {
                reset: false,
                skeHeaders: publication.stories.skeHeaders,
                skeFooters: publication.stories.skeFooters,
                skeListLevel: null,
                drawingAnchor: null,
            });
        }
        skeletonData.pages[publication.pageIndex] = hydrateDocumentSkeletonPage(
            publication.page,
            skeletonData,
            this._docViewModel.getSnapshot()
        );
        this._compactMaterializedPages(skeletonData, materializedPageRange);
        this._dirty$.next(true);
        this._layoutPageMaterialized$.next();
        return true;
    }

    private _compactMaterializedPages(
        skeletonData: IDocumentSkeletonCached,
        materializedPageRange: IDocumentLayoutPageRange
    ): void {
        const placeholders: IDocumentSkeletonPage[] = [];
        for (let pageIndex = 0; pageIndex < skeletonData.pages.length; pageIndex++) {
            if (
                pageIndex >= materializedPageRange.startPageIndex &&
                pageIndex <= materializedPageRange.endPageIndex
            ) {
                continue;
            }
            const page = skeletonData.pages[pageIndex];
            if (page.isLayoutPlaceholder || page.isMaterializationPlaceholder) {
                continue;
            }
            const placeholder = clonePageMaterializationPlaceholderForPublish(page);
            skeletonData.pages[pageIndex] = placeholder;
            placeholders.push(placeholder);
        }
        setPageParent(placeholders, skeletonData);
    }

    private _applyExternalLayoutResources(
        skeletonData: IDocumentSkeletonCached,
        resources: IDocumentLayoutResourcePublication
    ): void {
        if (resources.reset) {
            skeletonData.skeHeaders.clear();
            skeletonData.skeFooters.clear();
        }
        for (const [segmentId, pagesByWidth] of resources.skeHeaders) {
            let hydratedPagesByWidth = skeletonData.skeHeaders.get(segmentId);
            if (hydratedPagesByWidth == null) {
                hydratedPagesByWidth = new Map();
                skeletonData.skeHeaders.set(segmentId, hydratedPagesByWidth);
            }
            for (const [width, page] of pagesByWidth) {
                hydratedPagesByWidth.set(
                    width,
                    hydrateDocumentSkeletonPage(page, undefined, this._docViewModel.getSnapshot())
                );
            }
        }
        for (const [segmentId, pagesByWidth] of resources.skeFooters) {
            let hydratedPagesByWidth = skeletonData.skeFooters.get(segmentId);
            if (hydratedPagesByWidth == null) {
                hydratedPagesByWidth = new Map();
                skeletonData.skeFooters.set(segmentId, hydratedPagesByWidth);
            }
            for (const [width, page] of pagesByWidth) {
                hydratedPagesByWidth.set(
                    width,
                    hydrateDocumentSkeletonPage(page, undefined, this._docViewModel.getSnapshot())
                );
            }
        }
    }

    private _resolveProtectedContinuousPublication(
        skeletonData: IDocumentSkeletonCached,
        publication: IDocumentLayoutBlockGeometryPublication,
        protectedEndOffset: number
    ): IDocumentLayoutBlockGeometryPublication | null {
        const { flow } = publication.block;
        const firstUnprotectedLineOffset = flow.lines.findIndex((line) => line.st > protectedEndOffset);
        if (firstUnprotectedLineOffset < 0) {
            return null;
        }

        const existingColumn = skeletonData.pages[publication.block.pageIndex]
            ?.sections[flow.sectionIndex]
            ?.columns[flow.columnIndex];
        if (existingColumn == null) {
            // A retained folded window can omit sections restored by this generation.
            // Commit the queued canonical Worker geometry together when it completes.
            return null;
        }

        const firstUnprotectedLine = flow.lines[firstUnprotectedLineOffset];
        const matchingTailLineIndex = existingColumn.lines.findIndex(
            (line) => line.st >= firstUnprotectedLine.st
        );
        const targetLineIndex = matchingTailLineIndex < 0
            ? existingColumn.lines.length
            : matchingTailLineIndex;

        if (firstUnprotectedLineOffset > 0) {
            const mainBoundaryLine = existingColumn.lines[targetLineIndex - 1];
            const workerBoundaryLine = flow.lines[firstUnprotectedLineOffset - 1];
            if (
                mainBoundaryLine == null ||
                mainBoundaryLine.st !== workerBoundaryLine.st ||
                mainBoundaryLine.ed !== workerBoundaryLine.ed
            ) {
                // Async Custom Block measurement can change wrapping while the
                // Worker is already computing the suffix. A different logical
                // boundary cannot be spliced safely, so retain Main's interaction
                // window and apply the queued canonical Worker result at completion.
                return null;
            }
            if (
                mainBoundaryLine.top !== workerBoundaryLine.top ||
                mainBoundaryLine.lineHeight !== workerBoundaryLine.lineHeight ||
                mainBoundaryLine.width !== workerBoundaryLine.width
            ) {
                // A Custom Block, font, or host viewport can finish measuring
                // after Main publishes the interaction window but before Worker
                // captures its geometry. The continuation identity still matches,
                // while every coordinate after it belongs to a different layout.
                // Keep Main visible and commit the canonical Worker result only
                // after completion instead of translating a partial collection of
                // lines, tables, drawings, and column groups independently.
                return null;
            }
        }

        return {
            ...publication,
            block: {
                ...publication.block,
                flow: {
                    ...flow,
                    lineIndex: targetLineIndex,
                    lines: flow.lines.slice(firstUnprotectedLineOffset),
                },
            },
        };
    }

    /**
     * Returns a cloned snapshot of the most recent layout's bounded pagination counters.
     * These diagnostics describe renderer work and are not part of the document model.
     */
    getPaginationMetrics(): Nullable<IDocumentPaginationMetrics> {
        return this._paginationMetrics == null ? null : { ...this._paginationMetrics };
    }

    resetInitialWidth() {
        this._initialWidth = 0;
    }

    getActualSize() {
        const skeletonData = this.getSkeletonData();
        let actualWidth = 0;
        let actualHeight = 0;

        skeletonData?.pages.forEach((page) => {
            const { width, height } = page;
            actualWidth = Math.max(this._initialWidth, width);
            this._initialWidth = actualWidth;
            actualHeight += height;
        });

        return {
            actualWidth,
            actualHeight,
        };
    }

    private _getPageActualWidth(page: IDocumentSkeletonPage) {
        let maxWidth = Number.NEGATIVE_INFINITY;
        for (const section of page.sections) {
            for (const column of section.columns) {
                for (const line of column.lines) {
                    let lineWidth = 0;
                    for (const divide of line.divides) {
                        for (const glyph of divide.glyphGroup) {
                            lineWidth += glyph.width;
                        }
                    }
                    maxWidth = Math.max(maxWidth, lineWidth);
                }
            }
        }

        return maxWidth;
    }

    getPageSize() {
        return this.getViewModel().getDataModel().documentStyle.pageSize;
    }

    findPositionByGlyph(glyph: IDocumentSkeletonGlyph, segmentPage: number): Nullable<INodeSearch> {
        const divide = glyph.parent;
        const line = divide?.parent;
        const column = line?.parent;
        const section = column?.parent;
        const page = section?.parent;
        const skeletonData = this.getSkeletonData();

        if (!divide || !column || !section || !page || !skeletonData) {
            return;
        }

        const pageType = page.type;

        const glyphIndex = divide.glyphGroup.indexOf(glyph);

        const divideIndex = line.divides.indexOf(divide);

        const lineIndex = column.lines.indexOf(line);

        const columnIndex = section.columns.indexOf(column);

        const sectionIndex = page.sections.indexOf(section);

        let pageIndex = -1;

        const { path, segmentId } = getPagePath(page);

        switch (pageType) {
            case DocumentSkeletonPageType.HEADER:
            case DocumentSkeletonPageType.FOOTER: {
                pageIndex = 0;
                break;
            }

            case DocumentSkeletonPageType.BODY: {
                pageIndex = skeletonData.pages.indexOf(page);
                break;
            }

            case DocumentSkeletonPageType.NOTE:
            case DocumentSkeletonPageType.CELL: {
                pageIndex = typeof path[1] === 'number' ? path[1] : segmentPage;
                break;
            }

            default: {
                throw new Error('Invalid page type');
            }
        }

        return {
            glyph: glyphIndex,
            divide: divideIndex,
            line: lineIndex,
            column: columnIndex,
            section: sectionIndex,
            page: pageIndex,
            segmentPage,
            pageType,
            ...(pageType === DocumentSkeletonPageType.CELL && path[0] !== 'pages' && segmentId ? { segmentId } : {}),
            path,
        };
    }

    findCharIndexByPosition(position: INodePosition): Nullable<number> {
        const glyph = this.findGlyphByPosition(position);
        const divide = glyph?.parent;

        if (divide == null) {
            return;
        }

        const { st, glyphGroup } = divide;

        let index = st;

        for (const g of glyphGroup) {
            if (g === glyph) {
                break;
            }

            index += g.count;
        }

        return position.isBack ? index : (index + glyph!.count);
    }

    findNodePositionByCharIndex(charIndex: number, isBack: boolean = true, segmentId = '', segmentPIndex = -1): Nullable<INodePosition> {
        const nodes = this._findNodeByIndex(charIndex, segmentId, segmentPIndex, isBack);

        if (nodes == null) {
            return;
        }

        const skeletonData = this.getSkeletonData();

        if (!skeletonData) {
            return;
        }

        const pages = skeletonData.pages;

        const { glyph, divide, line, column, section, page, segmentPageIndex, pageType } = nodes;

        const { path, segmentId: ownerSegmentId } = getPagePath(page);

        let pageIndex = -1;

        switch (pageType) {
            case DocumentSkeletonPageType.HEADER:
            case DocumentSkeletonPageType.FOOTER: {
                pageIndex = 0;
                break;
            }

            case DocumentSkeletonPageType.BODY: {
                pageIndex = pages.indexOf(page);
                break;
            }

            case DocumentSkeletonPageType.NOTE:
            case DocumentSkeletonPageType.CELL: {
                pageIndex = typeof path[1] === 'number' ? path[1] : segmentPageIndex;
                break;
            }

            default: {
                throw new Error('Invalid page type');
            }
        }

        return {
            glyph: divide.glyphGroup.indexOf(glyph),
            divide: line.divides.indexOf(divide),
            line: column.lines.indexOf(line),
            column: section.columns.indexOf(column),
            section: page.sections.indexOf(section),
            page: pageIndex,
            pageType,
            segmentPage: segmentPageIndex,
            isBack,
            ...(pageType === DocumentSkeletonPageType.CELL && path[0] !== 'pages' && (segmentId || ownerSegmentId) ? { segmentId: segmentId || ownerSegmentId } : {}),
            path,
        };
    }

    findBodyPageIndexByCharIndex(charIndex: number): number {
        return this._findBodyPageIndex(this._skeletonData?.pages ?? [], charIndex);
    }

    findNodeByCharIndex(charIndex: number, segmentId = '', segmentPageIndex = -1): Nullable<IDocumentSkeletonGlyph> {
        const nodes = this._findNodeByIndex(charIndex, segmentId, segmentPageIndex);

        return nodes?.glyph;
    }

    findGlyphByPosition(position: Nullable<INodePosition>) {
        if (position == null) {
            return;
        }

        const skeletonData = this.getSkeletonData();

        if (skeletonData == null) {
            return;
        }

        const { pages, skeFooters, skeHeaders } = skeletonData;

        const { divide, line, column, section, segmentPage, pageType, path, segmentId } = position;

        let { glyph } = position;

        let skePage: Nullable<IDocumentSkeletonPage> = null;

        if (pageType === DocumentSkeletonPageType.HEADER || pageType === DocumentSkeletonPageType.FOOTER) {
            skePage = pages[segmentPage];
            const { headerId, footerId, pageWidth } = skePage;

            if (pageType === DocumentSkeletonPageType.HEADER) {
                const skeHeader = skeHeaders.get(headerId)?.get(skePage.headerLayoutKey ?? pageWidth);
                if (skeHeader == null) {
                    return;
                } else {
                    skePage = skeHeader;
                }
            } else if (pageType === DocumentSkeletonPageType.FOOTER) {
                const skeFooter = skeFooters.get(footerId)?.get(skePage.footerLayoutKey ?? pageWidth);
                if (skeFooter == null) {
                    return;
                } else {
                    skePage = skeFooter;
                }
            }
        } else if (pageType === DocumentSkeletonPageType.CELL && path[0] !== 'pages') {
            skePage = getSegmentPageFromRelativePath(skeletonData, segmentPage, path, segmentId);
        } else {
            skePage = getPageFromPath(skeletonData, path);
        }

        if (skePage == null) {
            return;
        }

        const glyphGroup =
            skePage.sections[section].columns[column].lines[line].divides[divide].glyphGroup;

        glyph = Math.min(glyph, glyphGroup.length - 1);

        if (glyphGroup[glyph].glyphType === GlyphType.LIST) {
            glyph += 1;
        }

        return glyphGroup[glyph];
    }

    findEditAreaByCoord(
        coord: Vector2,
        pageLayoutType: PageLayoutType,
        pageMarginLeft: number,
        pageMarginTop: number
    ): {
        editArea: DocumentEditArea;
        pageNumber: number;
        page: Nullable<IDocumentSkeletonPage>;
    } {
        const { x, y } = coord;
        let editArea = DocumentEditArea.BODY;
        let pageNumber = -1;
        let pageSkeleton = null;
        const skeletonData = this.getSkeletonData();

        if (skeletonData == null) {
            return {
                editArea,
                page: pageSkeleton,
                pageNumber,
            };
        }

        this._findLiquid.reset();

        const { pages } = skeletonData;

        for (let i = 0, len = pages.length; i < len; i++) {
            const page = pages[i];

            const { marginTop, marginBottom, pageWidth, pageHeight } = page;

            if (
                x > this._findLiquid.x && x < this._findLiquid.x + pageWidth &&
                y > this._findLiquid.y && y < this._findLiquid.y + marginTop
            ) {
                editArea = DocumentEditArea.HEADER;
                pageSkeleton = page;
                pageNumber = i;
                break;
            }

            if (
                x > this._findLiquid.x && x < this._findLiquid.x + pageWidth &&
                y > this._findLiquid.y + marginTop && y < this._findLiquid.y + pageHeight - marginBottom
            ) {
                editArea = DocumentEditArea.BODY;
                pageSkeleton = page;
                pageNumber = i;
                break;
            }

            if (
                x > this._findLiquid.x && x < this._findLiquid.x + pageWidth &&
                y > this._findLiquid.y + pageHeight - marginBottom && y < this._findLiquid.y + pageHeight
            ) {
                editArea = DocumentEditArea.FOOTER;
                pageSkeleton = page;
                pageNumber = i;
                break;
            }

            this._translatePage(page, pageLayoutType, pageMarginLeft, pageMarginTop);
        }

        return {
            editArea,
            page: pageSkeleton,
            pageNumber,
        };
    }

    findNodeByCoord(
        coord: Vector2,
        pageLayoutType: PageLayoutType,
        pageMarginLeft: number,
        pageMarginTop: number,
        restrictions?: IFindNodeRestrictions
    ): Nullable<INodeInfo> {
        const hit = this._findNodeByCoord(coord, pageLayoutType, pageMarginLeft, pageMarginTop, restrictions);
        const layout = this._activeLayout;
        if (hit != null && layout?.mode === 'continuous' && layout.reason === 'edit' && !layout.complete && !layout.anchorPublished) {
            // A continuous document has only one physical page. Its unaffected
            // paragraphs remain editable while the changed paragraph is laid out;
            // the page-based preview guard would otherwise disable the whole Doc.
            const dirtyStart = layout.invalidation?.oldStart ?? layout.priorityAnchor ?? 0;
            const paragraphEnd = hit.node.parent?.parent?.paragraphIndex;
            if (paragraphEnd == null || paragraphEnd >= dirtyStart) {
                return null;
            }
        }
        return hit;
    }

    private _findNodeByCoord(
        coord: Vector2,
        pageLayoutType: PageLayoutType,
        pageMarginLeft: number,
        pageMarginTop: number,
        restrictions?: IFindNodeRestrictions
    ): Nullable<INodeInfo> {
        const { x, y } = coord;

        const skeletonData = this.getSkeletonData();
        if (skeletonData == null) {
            return;
        }

        const cache: INearestCache = {
            nearestNodeList: [],
            nearestNodeDistanceList: [],
        };

        const { pages, skeHeaders, skeFooters } = skeletonData;
        const { editArea, page: targetPage, pageNumber } = this.findEditAreaByCoord(coord, pageLayoutType, pageMarginLeft, pageMarginTop);
        // Placeholder pages have no current caret geometry. Do not let nearest-
        // glyph fallback resolve their clicks against an adjacent editable page.
        if (targetPage?.isLayoutPlaceholder || targetPage?.isMaterializationPlaceholder) {
            return null;
        }
        const layout = this._activeLayout;
        if (targetPage == null && (layout != null || this._externalLayoutProgress != null)) {
            return null;
        }
        // Before Main publishes the edited page, retained geometry is only a
        // visual preview. Only its unaffected prefix still accepts new pointers;
        // ongoing native input continues through the logical selection instead.
        if (layout?.mode === 'paginated' && layout.reason === 'edit' && !layout.complete && !layout.anchorPublished && pageNumber >= layout.stablePageCount) {
            return null;
        }
        const pageLength = pages.length;

        this._findLiquid.reset();
        if (restrictions == null || restrictions.strict === false) {
            for (let pi = 0; pi < pageLength; pi++) {
                const page = pages[pi];
                let insideNoteArea = false;
                for (const note of page.notes ?? []) {
                    const left = this._findLiquid.x + note.left;
                    const top = this._findLiquid.y + note.top;
                    if (x < left || x > left + note.page.pageWidth || y < top || y > top + note.page.height) {
                        continue;
                    }
                    insideNoteArea = true;
                    const noteCache: INearestCache = { nearestNodeList: [], nearestNodeDistanceList: [] };
                    const match = this._collectNearestNode(note.page, DocumentSkeletonPageType.NOTE, page, note.noteId, pi, noteCache, x, y, pageLength);
                    if (match) {
                        return match;
                    }
                    cache.nearestNodeList.push(...noteCache.nearestNodeList);
                    cache.nearestNodeDistanceList.push(...noteCache.nearestNodeDistanceList);
                }
                if (insideNoteArea) {
                    return this._getNearestNode(cache.nearestNodeList, cache.nearestNodeDistanceList);
                }
                this._translatePage(page, pageLayoutType, pageMarginLeft, pageMarginTop);
            }
        }
        this._findLiquid.reset();
        if (restrictions == null) {
            for (let pi = 0; pi < pageLength; pi++) {
                const page = pages[pi];
                const { headerId, footerId, pageWidth } = page;

                let exactMatch: Nullable<INodeInfo> = null;

                if (editArea === DocumentEditArea.HEADER || editArea === DocumentEditArea.FOOTER) {
                    const headerSke = skeHeaders.get(headerId)?.get(page.headerLayoutKey ?? pageWidth) as IDocumentSkeletonPage;

                    if (headerSke) {
                        exactMatch = this._collectNearestNode(
                            headerSke,
                            DocumentSkeletonPageType.HEADER,
                            page,
                            headerId,
                            pi,
                            cache,
                            x,
                            y,
                            pageLength
                        );
                    }

                    const footerSke = skeFooters.get(footerId)?.get(page.footerLayoutKey ?? pageWidth) as IDocumentSkeletonPage;

                    if (footerSke) {
                        exactMatch = exactMatch ?? this._collectNearestNode(
                            footerSke,
                            DocumentSkeletonPageType.FOOTER,
                            page,
                            footerId,
                            pi,
                            cache,
                            x,
                            y,
                            pageLength
                        );
                    }
                } else {
                    const BODY_SEGMENT_ID = '';
                    exactMatch = this._collectNearestNode(
                        page,
                        DocumentSkeletonPageType.BODY,
                        page,
                        BODY_SEGMENT_ID,
                        pi,
                        cache,
                        x,
                        y,
                        pageLength
                    );
                }

                if (exactMatch) {
                    return exactMatch;
                }

                this._translatePage(page, pageLayoutType, pageMarginLeft, pageMarginTop);
            }
        } else {
            const { segmentId, segmentPage, strict } = restrictions;
            let exactMatch: Nullable<INodeInfo> = null;

            if (strict && this._docViewModel.getNoteTreeMap().has(segmentId)) {
                for (let pi = 0; pi < pageLength; pi++) {
                    const page = pages[pi];
                    for (const note of page.notes ?? []) {
                        if (note.noteId === segmentId) {
                            exactMatch = this._collectNearestNode(note.page, DocumentSkeletonPageType.NOTE, page, segmentId, pi, cache, x, y, pageLength);
                        }
                    }
                    this._translatePage(page, pageLayoutType, pageMarginLeft, pageMarginTop);
                }
                return exactMatch ?? this._getNearestNode(cache.nearestNodeList, cache.nearestNodeDistanceList);
            }

            if (strict === false) {
                for (let pi = 0; pi < pageLength; pi++) {
                    const page = pages[pi];
                    const { headerId, footerId, pageWidth } = page;

                    if (segmentId !== '' && !this._docViewModel.getNoteTreeMap().has(segmentId)) {
                        const headerSke = skeHeaders.get(headerId)?.get(page.headerLayoutKey ?? pageWidth) as IDocumentSkeletonPage;

                        if (headerSke) {
                            exactMatch = this._collectNearestNode(
                                headerSke,
                                DocumentSkeletonPageType.HEADER,
                                page,
                                headerId,
                                pi,
                                cache,
                                x,
                                y,
                                pageLength
                            );
                        }

                        const footerSke = skeFooters.get(footerId)?.get(page.footerLayoutKey ?? pageWidth) as IDocumentSkeletonPage;

                        if (footerSke) {
                            exactMatch = exactMatch ?? this._collectNearestNode(
                                footerSke,
                                DocumentSkeletonPageType.FOOTER,
                                page,
                                footerId,
                                pi,
                                cache,
                                x,
                                y,
                                pageLength
                            );
                        }
                    } else {
                        const BODY_SEGMENT_ID = '';
                        exactMatch = this._collectNearestNode(
                            page,
                            DocumentSkeletonPageType.BODY,
                            page,
                            BODY_SEGMENT_ID,
                            pi,
                            cache,
                            x,
                            y,
                            pageLength
                        );
                    }

                    if (exactMatch) {
                        return exactMatch;
                    }

                    this._translatePage(page, pageLayoutType, pageMarginLeft, pageMarginTop);
                }
            } else {
                for (let pi = 0; pi < pageLength; pi++) {
                    const page = pages[pi];

                    if (segmentId) {
                        if (segmentPage !== pi) {
                            this._translatePage(page, pageLayoutType, pageMarginLeft, pageMarginTop);
                            continue;
                        }

                        const { headerId, pageWidth } = page;

                        const segmentSke = segmentId === headerId ? skeHeaders.get(segmentId)?.get(page.headerLayoutKey ?? pageWidth) : skeFooters.get(segmentId)?.get(page.footerLayoutKey ?? pageWidth);
                        if (segmentSke) {
                            exactMatch = this._collectNearestNode(
                                segmentSke,
                                segmentId === headerId ? DocumentSkeletonPageType.HEADER : DocumentSkeletonPageType.FOOTER,
                                page,
                                segmentId,
                                segmentPage,
                                cache,
                                x,
                                y,
                                pageLength
                            );
                        }
                    } else {
                        const BODY_SEGMENT_ID = '';
                        exactMatch = this._collectNearestNode(
                            page,
                            DocumentSkeletonPageType.BODY,
                            page,
                            BODY_SEGMENT_ID,
                            pi,
                            cache,
                            x,
                            y,
                            pageLength
                        );
                    }

                    if (exactMatch) {
                        return exactMatch;
                    }

                    this._translatePage(page, pageLayoutType, pageMarginLeft, pageMarginTop);
                }
            }
        }

        return this._getNearestNode(cache.nearestNodeList, cache.nearestNodeDistanceList);
    }

    private _collectNearestNode(
        segmentPage: IDocumentSkeletonPage,
        pageType: DocumentSkeletonPageType,
        page: IDocumentSkeletonPage,
        segmentId: string,
        pi: number,
        cache: INearestCache,
        x: number,
        y: number,
        pageLength: number,
        nestLevel: number = 0,
        allowPageOverflow = false
    ): Nullable<INodeInfo> {
        this._findLiquid.translateSave();
        const { bounds, paddingLeft, paddingTop } = this._getHitTestPageLayout(segmentPage, pageType, page);
        const { left: pageLeft, right: pageRight, top: pageTop, bottom: pageBottom } = bounds;

        let pointInPage = allowPageOverflow || (x >= pageLeft
            && x <= pageRight
            && y >= pageTop
            && y <= pageBottom);

        // Handle the outmost page.
        if (nestLevel === 0 && pageType === DocumentSkeletonPageType.BODY) {
            // TODO: Use page margin top as page gap now, need to consider the page gap in the future.
            const halfMarginTop = page.originMarginTop / 2;
            pointInPage = (pi === 0 || y >= pageTop - halfMarginTop)
                && (pi === pageLength - 1 || y <= pageBottom + halfMarginTop);
        }

        if (segmentPage.cellTextDirection === 'tbRlV') {
            const physicalX = x;
            x = pageLeft + y - pageTop;
            y = pageTop + segmentPage.pageWidth - (physicalX - pageLeft);
        }

        this._findLiquid.translate(paddingLeft, paddingTop);

        if (pointInPage) {
            const textMatch = this._collectNearestTextNode(segmentPage, {
                segmentPage: pageType === DocumentSkeletonPageType.BODY ? -1 : pi,
                segmentId,
            }, cache, x, y, nestLevel);
            if (textMatch) {
                this._findLiquid.translateRestore();
                return textMatch;
            }
        }

        const tableMatch = pointInPage
            ? this._collectNearestTableNode(segmentPage, segmentId, pi, cache, x, y, pageLength, nestLevel)
            : undefined;
        const exactMatch = tableMatch ?? this._collectNearestColumnGroupNode(segmentPage, segmentId, pi, x, y, pageLength, nestLevel);
        this._findLiquid.translateRestore();
        return exactMatch;
    }

    private _getHitTestPageLayout(
        segmentPage: IDocumentSkeletonPage,
        pageType: DocumentSkeletonPageType,
        page: IDocumentSkeletonPage
    ): { bounds: IBoundRectNoAngle; paddingLeft: number; paddingTop: number } {
        const note = pageType === DocumentSkeletonPageType.NOTE
            ? page.notes?.find((fragment) => fragment.page === segmentPage)
            : undefined;
        const left = this._findLiquid.x + (note?.left ?? 0);
        const footerOffset = pageType === DocumentSkeletonPageType.FOOTER ? page.pageHeight - segmentPage.pageHeight : 0;
        const top = this._findLiquid.y + (note?.top ?? footerOffset);
        const bounds = {
            left,
            top,
            right: left + (note ? segmentPage.pageWidth : page.pageWidth),
            bottom: top + (note ? segmentPage.height : segmentPage.pageHeight),
        };
        let paddingLeft = page.marginLeft;
        let paddingTop = page.marginTop;
        switch (pageType) {
            case DocumentSkeletonPageType.NOTE:
                paddingLeft = note?.left ?? paddingLeft;
                paddingTop = note?.top ?? paddingTop;
                break;
            case DocumentSkeletonPageType.HEADER:
                // Header/footer stories inherit their owning physical page's left margin.
                paddingTop = segmentPage.marginTop;
                break;
            case DocumentSkeletonPageType.FOOTER:
                paddingTop = page.pageHeight - segmentPage.height - segmentPage.marginBottom;
                break;
        }
        return { bounds, paddingLeft, paddingTop };
    }

    private _collectNearestTableNode(
        segmentPage: IDocumentSkeletonPage,
        segmentId: string,
        pi: number,
        cache: INearestCache,
        x: number,
        y: number,
        pageLength: number,
        nestLevel: number
    ): Nullable<INodeInfo> {
        const { skeTables } = segmentPage;
        let exactMatch: Nullable<INodeInfo>;
        if (skeTables.size > 0) {
            const unitId = this._docViewModel.getDataModel().getUnitId?.() ?? '';
            for (const table of Array.from(skeTables.values()).reverse()) {
                const { top: tableTop, left: tableLeft, rows } = table;
                const sourceTableId = getTableIdAndSliceIndex(table.tableId).tableId;
                const viewport = getDocsTableRenderViewport(unitId, sourceTableId);

                this._findLiquid.translateSave();
                this._findLiquid.translate(tableLeft, tableTop);
                const pointInTable = x >= this._findLiquid.x && x <= this._findLiquid.x + table.width
                    && y >= this._findLiquid.y && y <= this._findLiquid.y + table.height;
                const tableCache: INearestCache = { nearestNodeList: [], nearestNodeDistanceList: [] };
                if (hasDocsTableHorizontalViewport(viewport)) {
                    // Hit-test coordinates already include this page's padding.
                    const visibleLeft = this._findLiquid.x - (viewport.leadingInsetLeft ?? 0);
                    const visibleRight = visibleLeft + viewport.viewportWidth;
                    if (x < visibleLeft || x > visibleRight) {
                        this._findLiquid.translateRestore();
                        continue;
                    }

                    this._findLiquid.translate(-viewport.scrollLeft, 0);
                }

                for (const row of rows) {
                    const { top: rowTop, cells, isRepeatRow } = row;

                    // Cursor should not in repeat row.
                    if (isRepeatRow) {
                        continue;
                    }

                    this._findLiquid.translateSave();
                    this._findLiquid.translate(0, rowTop);

                    for (const cell of cells) {
                        const { left: cellLeft } = cell;

                        this._findLiquid.translateSave();
                        this._findLiquid.translate(cellLeft, 0);

                        exactMatch = exactMatch ?? this._collectNearestNode(
                            cell,
                            DocumentSkeletonPageType.CELL,
                            cell,
                            segmentId,
                            pi,
                            tableCache,
                            x,
                            y,
                            pageLength,
                            nestLevel + 1
                        );

                        this._findLiquid.translateRestore();
                    }

                    this._findLiquid.translateRestore();
                }

                this._findLiquid.translateRestore();
                if (pointInTable) {
                    // Blank cell padding still belongs to the topmost painted table.
                    exactMatch ??= this._getNearestNode(tableCache.nearestNodeList, tableCache.nearestNodeDistanceList);
                }
                if (exactMatch) {
                    break;
                }
                cache.nearestNodeList.push(...tableCache.nearestNodeList);
                cache.nearestNodeDistanceList.push(...tableCache.nearestNodeDistanceList);
            }
        }

        return exactMatch;
    }

    private _collectNearestColumnGroupNode(
        segmentPage: IDocumentSkeletonPage,
        segmentId: string,
        pi: number,
        x: number,
        y: number,
        pageLength: number,
        nestLevel: number
    ): Nullable<INodeInfo> {
        const { skeColumnGroups } = segmentPage;
        let exactMatch: Nullable<INodeInfo>;
        if (skeColumnGroups && skeColumnGroups.size > 0) {
            for (const columnGroup of skeColumnGroups.values()) {
                const { top: columnGroupTop, left: columnGroupLeft, width: columnGroupWidth, height: columnGroupHeight, columns } = columnGroup;
                const absoluteColumnGroupLeft = this._findLiquid.x + columnGroupLeft;
                const absoluteColumnGroupTop = this._findLiquid.y + columnGroupTop;
                const allowOverflow = columnGroup.columnGroupSource?.clipContent === BooleanNumber.FALSE;

                if (
                    !allowOverflow && (x < absoluteColumnGroupLeft ||
                    x > absoluteColumnGroupLeft + columnGroupWidth ||
                    y < absoluteColumnGroupTop ||
                    y > absoluteColumnGroupTop + columnGroupHeight)
                ) {
                    continue;
                }

                this._findLiquid.translateSave();
                this._findLiquid.translate(columnGroupLeft, columnGroupTop);

                for (const column of columns) {
                    const absoluteColumnLeft = absoluteColumnGroupLeft + column.left;
                    const absoluteColumnTop = absoluteColumnGroupTop + column.top;
                    const bounds = allowOverflow
                        ? resolveUnclippedColumnHitBounds(column)
                        : { left: 0, top: 0, right: column.width, bottom: column.height };

                    if (
                        x < absoluteColumnLeft + bounds.left ||
                        x > absoluteColumnLeft + bounds.right ||
                        y < absoluteColumnTop + bounds.top ||
                        y > absoluteColumnTop + bounds.bottom
                    ) {
                        continue;
                    }

                    const nestedCache: INearestCache = {
                        nearestNodeList: [],
                        nearestNodeDistanceList: [],
                    };

                    this._findLiquid.translateSave();
                    this._findLiquid.translate(column.left, column.top);

                    exactMatch = exactMatch ?? this._collectNearestNode(
                        column.page,
                        DocumentSkeletonPageType.CELL,
                        column.page,
                        segmentId,
                        pi,
                        nestedCache,
                        x,
                        y,
                        pageLength,
                        nestLevel + 1,
                        allowOverflow
                    ) ?? this._getNearestNode(nestedCache.nearestNodeList, nestedCache.nearestNodeDistanceList);

                    this._findLiquid.translateRestore();
                }

                this._findLiquid.translateRestore();
            }
        }

        return exactMatch;
    }

    private _collectNearestTextNode(
        page: IDocumentSkeletonPage,
        segment: Pick<INodeInfo, 'segmentId' | 'segmentPage'>,
        cache: INearestCache,
        x: number,
        y: number,
        nestLevel: number
    ): Nullable<INodeInfo> {
        if (page.renderConfig?.useTextInkForHitTesting === BooleanNumber.TRUE) {
            return this._collectNearestInkNode(page, segment, cache, x, y, nestLevel);
        }
        let nearestDistanceY = Number.POSITIVE_INFINITY;
        const { x: originX, y: originY } = this._findLiquid;
        for (const section of page.sections) {
            for (const column of section.columns) {
                for (const line of column.lines) {
                    if (line.type === LineType.BLOCK) {
                        continue;
                    }
                    const startY = originY + (section.top ?? 0) + line.top;
                    const endY = startY + (line.lineHeight ?? 0);
                    const sameLine = y >= startY && y <= endY;
                    const distanceY = sameLine ? Number.NEGATIVE_INFINITY : Math.abs(y - endY);
                    if (distanceY > nearestDistanceY) {
                        continue;
                    }
                    for (const divide of line.divides) {
                        const divideLeft = originX + column.left + divide.left + divide.paddingLeft;
                        for (const glyph of divide.glyphGroup) {
                            if (!isHitTestAddressableGlyph(glyph)) {
                                continue;
                            }
                            const startX = divideLeft + glyph.left;
                            const endX = startX + glyph.width;
                            const contentTop = startY + (line.marginTop ?? 0) + (line.paddingTop ?? 0);
                            const node = {
                                node: glyph,
                                ...segment,
                                ratioX: x / (startX + endX),
                                ratioY: y / (startY + endY),
                                isInsideGlyph: x >= startX && x <= endX && y >= contentTop && y <= contentTop + line.contentHeight,
                            };
                            if (sameLine && x >= startX && x <= endX) {
                                return node;
                            }
                            if (distanceY < nearestDistanceY) {
                                nearestDistanceY = distanceY;
                                cache.nearestNodeList = [];
                                cache.nearestNodeDistanceList = [];
                            }
                            if (distanceY === nearestDistanceY) {
                                cache.nearestNodeList.push(node);
                                cache.nearestNodeDistanceList.push({ coordInPage: true, distance: Math.abs(x - endX), nestLevel });
                            }
                        }
                    }
                }
            }
        }
    }

    private _collectNearestInkNode(
        page: IDocumentSkeletonPage,
        segment: Pick<INodeInfo, 'segmentId' | 'segmentPage'>,
        cache: INearestCache,
        x: number,
        y: number,
        nestLevel: number
    ): Nullable<INodeInfo> {
        let nearestDistanceY = Number.POSITIVE_INFINITY;
        let positionedMatch: Nullable<INodeInfo>;
        let positionedDistance = Number.POSITIVE_INFINITY;
        let positionedMatchHasText = false;
        const { x: originX, y: originY } = this._findLiquid;
        for (const section of page.sections) {
            for (const column of section.columns) {
                for (const line of column.lines) {
                    if (line.type === LineType.BLOCK) {
                        continue;
                    }
                    const startY = originY + (section.top ?? 0) + line.top
                        + (line.marginTop ?? 0) + (line.paddingTop ?? 0);
                    const endY = startY + line.contentHeight;
                    const hitsLine = y >= startY && y <= endY;
                    for (const divide of line.divides) {
                        const divideLeft = originX + column.left + divide.left + divide.paddingLeft;
                        for (let index = 0; index < divide.glyphGroup.length; index++) {
                            const glyph = divide.glyphGroup[index];
                            if (!isHitTestAddressableGlyph(glyph)) {
                                continue;
                            }
                            const startX = divideLeft + glyph.left;
                            const endX = startX + glyph.width;
                            const { bBox, ts } = glyph;
                            let baseline = startY + line.asc;
                            if (page.renderConfig?.applyTextPosition === BooleanNumber.TRUE
                                && typeof ts?.pos === 'number' && Number.isFinite(ts.pos)) {
                                baseline -= ts.pos * 4 / 3;
                            }
                            if (ts?.va === BaselineOffset.SUPERSCRIPT) {
                                baseline -= bBox.spo;
                            } else if (ts?.va === BaselineOffset.SUBSCRIPT) {
                                baseline += bBox.sbo;
                            }
                            const hitsPaintedVerticalBounds = bBox.aba + bBox.abd > 0
                                && y >= baseline - bBox.aba && y <= baseline + bBox.abd;
                            const sameLine = hitsLine || hitsPaintedVerticalBounds;
                            const distanceY = sameLine ? Number.NEGATIVE_INFINITY : Math.abs(y - endY);
                            const node = {
                                node: glyph,
                                ...segment,
                                ratioX: x / (startX + endX),
                                ratioY: y / (startY + endY),
                                isInsideGlyph: x >= startX && x <= endX && sameLine,
                            };
                            const hitsGlyphAdvance = x >= startX && x <= endX;
                            if (sameLine) {
                                const usesPositionedAdvance = ts?.textAdvance !== undefined && glyph.content.length === 1 && !ts.textSkewX;
                                const previousGlyph = divide.glyphGroup[index - 1];
                                const nextGlyph = divide.glyphGroup[index + 1];
                                // Leader gaps should follow the nearer adjacent ink without attracting distant inline gaps.
                                const hitsNeighborAdvance = usesPositionedAdvance && glyph.content.trim().length > 0 && bBox.width > 0 && (
                                    (previousGlyph && x >= divideLeft + previousGlyph.left && x <= divideLeft + previousGlyph.left + previousGlyph.width)
                                    || (nextGlyph && x >= divideLeft + nextGlyph.left && x <= divideLeft + nextGlyph.left + nextGlyph.width)
                                );
                                if (hitsGlyphAdvance || hitsNeighborAdvance) {
                                    const glyphDistanceY = Math.max(baseline - bBox.aba - y, y - baseline - bBox.abd, 0);
                                    const paintedLeft = startX + (glyph.xOffset ?? 0);
                                    // bBox.width already includes the horizontal character scale.
                                    const glyphDistanceX = usesPositionedAdvance
                                        ? Math.max(paintedLeft - x, x - paintedLeft - bBox.width, 0)
                                        : 0;
                                    const distance = Math.hypot(glyphDistanceX, glyphDistanceY);
                                    const hasText = glyph.content.trim().length > 0;
                                    if (distance === 0 && hitsGlyphAdvance && hasText) {
                                        return node;
                                    }
                                    // Empty advances remain selectable, but must not steal overlapping visible text.
                                    if ((hasText && !positionedMatchHasText)
                                        || (hasText === positionedMatchHasText && distance < positionedDistance)) {
                                        positionedMatch = node;
                                        positionedDistance = distance;
                                        positionedMatchHasText = hasText;
                                    }
                                }
                            }
                            if (distanceY < nearestDistanceY) {
                                nearestDistanceY = distanceY;
                                cache.nearestNodeList = [];
                                cache.nearestNodeDistanceList = [];
                            }
                            if (distanceY === nearestDistanceY) {
                                cache.nearestNodeList.push(node);
                                cache.nearestNodeDistanceList.push({ coordInPage: true, distance: Math.abs(x - endX), nestLevel });
                            }
                        }
                    }
                }
            }
        }
        return positionedMatch;
    }

    private _getNearestNode(nearestNodeList: INodeInfo[], nearestNodeDistanceList: IDistance[]) {
        if (nearestNodeDistanceList.length === 0) {
            return;
        }

        if (nearestNodeDistanceList.length === 1) {
            return nearestNodeList[0];
        }

        let miniValue = nearestNodeDistanceList[0];

        for (let i = 1; i < nearestNodeDistanceList.length; i++) {
            const { distance, nestLevel, coordInPage } = nearestNodeDistanceList[i];

            if (nestLevel > miniValue.nestLevel) {
                miniValue = nearestNodeDistanceList[i];
                continue;
            }

            if (nestLevel === miniValue.nestLevel) {
                if (coordInPage === miniValue.coordInPage) {
                    if (distance < miniValue.distance) {
                        miniValue = nearestNodeDistanceList[i];
                        continue;
                    }
                } else {
                    if (coordInPage) {
                        miniValue = nearestNodeDistanceList[i];
                        continue;
                    }
                }
            }
        }

        const miniValueIndex = nearestNodeDistanceList.indexOf(miniValue);

        return nearestNodeList[miniValueIndex];
    }

    private _getPageBoundingBox(page: IDocumentSkeletonPage, pageLayoutType: PageLayoutType) {
        const { pageWidth, pageHeight } = page;
        const { x: startX, y: startY } = this._findLiquid;

        let endX = -1;
        let endY = -1;
        if (pageLayoutType === PageLayoutType.VERTICAL) {
            endX = pageWidth;
            endY = startY + pageHeight;
        } else if (pageLayoutType === PageLayoutType.HORIZONTAL) {
            endX = startX + pageWidth;
            endY = pageHeight;
        }

        return {
            startX,
            startY,
            endX,
            endY,
        };
    }

    private _translatePage(
        page: IDocumentSkeletonPage,
        pageLayoutType: PageLayoutType,
        pageMarginLeft: number,
        pageMarginTop: number
    ) {
        this._findLiquid.translatePage(page, pageLayoutType, pageMarginLeft, pageMarginTop);
    }

    private _getLayoutProgress(
        state: IIncrementalLayoutState,
        didPublish = false,
        didPublishAnchor = false
    ): IDocumentLayoutProgress {
        const pages = state.ctx.skeleton.pages;
        const pageCount = pages.length;
        const publicationComplete = state.complete && state.lastPublishedPageCount >= pageCount;
        const totalBlockCount = state.totalBlockCount;
        const processedBlockCount = state.processedBlockCount;
        const defaultEstimatedPageCount = Math.ceil(totalBlockCount / 20);
        const observedEstimatedPageCount = pageCount > 1 && processedBlockCount > 0
            ? Math.ceil(((pageCount - 1) * totalBlockCount) / processedBlockCount)
            : 0;
        const previousCompletePageCount = state.priorityAnchor == null
            ? 0
            : this._lastCompleteSkeletonData?.pages.length ?? 0;
        const mapPageCount = state.mode === 'paginated' && !publicationComplete ? this._mapExtent?.pages.length ?? 0 : 0;
        const estimatedPageCount = mapPageCount > 0
            ? Math.max(pageCount, mapPageCount)
            : state.mode === 'paginated' && !publicationComplete
                ? previousCompletePageCount > 0
                    ? Math.max(pageCount, previousCompletePageCount)
                    : Math.max(
                        pageCount,
                        Math.min(
                            Math.max(defaultEstimatedPageCount, observedEstimatedPageCount),
                            Math.max(defaultEstimatedPageCount * 4, pageCount)
                        )
                    )
                : pageCount;
        const firstPage = pages[0];
        const estimatedHeight = state.mode === 'continuous'
            ? publicationComplete
                ? (firstPage?.height ?? 0)
                : Math.max(
                    firstPage?.height ?? 0,
                    totalBlockCount * 32,
                    processedBlockCount > 0
                        ? ((firstPage?.height ?? 0) * totalBlockCount) / processedBlockCount
                        : 0
                )
            : estimatedPageCount * ((firstPage?.pageHeight ?? firstPage?.height ?? 0) + 14);

        return {
            generation: state.generation,
            publicationRevision: state.publicationRevision,
            paginationRevision: state.paginationRevision,
            didPublish,
            didPublishAnchor,
            publishedPageCount: state.lastPublishedPageCount,
            reason: state.reason,
            mode: state.mode,
            complete: publicationComplete,
            cancelled: state.cancelled,
            anchorReady: this._isPriorityAnchorReady(state),
            laidOutThrough: state.laidOutThrough,
            stableLaidOutThrough: state.complete ? state.laidOutThrough : state.stableLaidOutThrough,
            pageCount,
            processedBlockCount,
            totalBlockCount,
            estimatedPageCount,
            estimatedHeight,
            elapsedTime: getLayoutNow() - state.startedAt,
            maxBlockDuration: state.maxBlockDuration,
            interactionWindowComplete: state.interactionWindowComplete,
        };
    }

    private _tryConvergeUnaffectedTail(state: IIncrementalLayoutState): boolean {
        const invalidation = state.invalidation;
        const previous = this._lastCompleteSkeletonData;
        if (
            !state.reuseUnaffectedTail ||
            state.mode !== 'paginated' ||
            state.reason !== 'edit' ||
            invalidation == null ||
            previous == null ||
            state.priorityAnchor == null ||
            state.priorityPageIndex < 0 ||
            !this._isPriorityAnchorReady(state)
        ) {
            return false;
        }

        // Active pages carry block-local ranges until the normal publication
        // finalizer assigns body-absolute indexes. Finalize only the completed
        // prefix before comparing continuation checkpoints; the open last page
        // remains untouched and every page is finalized at most once.
        this._finalizePaginatedPagesForPublication(
            state,
            Math.max(0, state.ctx.skeleton.pages.length - 1)
        );

        const foreground = state.anchorPublished
            ? null
            : this._createPublishablePartialSkeleton(state, state.priorityPageIndex + 1);
        const currentPageIndex = foreground == null
            ? state.ctx.skeleton.pages.length - 2
            : state.priorityPageIndex;
        const currentPage = foreground?.pages[currentPageIndex] ?? state.ctx.skeleton.pages[currentPageIndex];
        if (currentPageIndex < state.priorityPageIndex || currentPage == null) {
            return false;
        }
        const currentPageEnd = currentPage.ed;
        const previousPageEnd = mapCurrentOffsetToPrevious(currentPageEnd, invalidation);
        const previousPageIndex = foreground == null
            ? previous.pages.findIndex((page, pageIndex) =>
                pageIndex >= state.priorityPageIndex &&
                page.ed === previousPageEnd
            )
            : state.priorityPageIndex;
        const previousPage = previous.pages[previousPageIndex];
        const mutationDelta = invalidation.newEnd - invalidation.oldEnd;
        if (
            previousPage == null ||
            !hasReusablePaginatedTailBoundary(
                previousPage,
                currentPage,
                invalidation,
                state.allowMetadataOnlyStructuralTailReuse
            )
        ) {
            return false;
        }

        const prefix = (foreground?.pages ?? state.ctx.skeleton.pages).slice(0, currentPageIndex + 1);
        const tail = previous.pages
            .slice(previousPageIndex + 1)
            .map((page) => {
                shiftPageCharacterOffsets(page, mutationDelta);
                return page;
            });

        state.ctx.skeleton.pages = [...prefix, ...tail];
        for (const [segmentId, pagesByWidth] of previous.skeHeaders) {
            state.ctx.skeleton.skeHeaders.set(segmentId, pagesByWidth);
        }
        for (const [segmentId, pagesByWidth] of previous.skeFooters) {
            state.ctx.skeleton.skeFooters.set(segmentId, pagesByWidth);
        }
        if (mutationDelta === 0) {
            // Reused pages retain their drawing anchors and list history as well
            // as their pixels. Later drawing moves and list edits consult these
            // resources even when the unchanged tail was never laid out again.
            for (const [segmentId, anchors] of previous.drawingAnchor ?? []) {
                let target = state.ctx.skeleton.drawingAnchor?.get(segmentId);
                if (target == null) {
                    target = new Map();
                    state.ctx.skeleton.drawingAnchor?.set(segmentId, target);
                }
                for (const [index, anchor] of anchors) {
                    if (!target.has(index) && (segmentId !== '' || index > previousPage.ed)) {
                        target.set(index, { ...anchor, elements: [...anchor.elements] });
                    }
                }
            }
            for (const [listId, levels] of previous.skeListLevel ?? []) {
                let target = state.ctx.skeleton.skeListLevel?.get(listId);
                if (target == null) {
                    target = [];
                    state.ctx.skeleton.skeListLevel?.set(listId, target);
                }
                levels.forEach((level, index) => {
                    const current = target[index] ?? [];
                    const existing = new Set(current.map(({ paragraph }) => paragraph.startIndex));
                    target[index] = [...current, ...(level ?? []).filter(({ paragraph }) =>
                        paragraph.startIndex > previousPage.ed && !existing.has(paragraph.startIndex)
                    )];
                });
            }
        }
        state.reusedTail = true;
        this._finishIncrementalLayout(state);
        return true;
    }

    private _isPriorityAnchorReady(state: IIncrementalLayoutState): boolean {
        const anchor = state.priorityAnchor;
        if (anchor == null || state.complete) {
            return true;
        }

        if (state.interactionPageComplete || state.anchorPublished) {
            return true;
        }

        // A pass laid out again for its fields publishes nothing before its end (_stepIncrementalLayout): looking
        // for the page of the anchor in it, at every slice, finalized copies of all its pages again and again.
        if (state.ctx.fieldCountCandidates != null) {
            return false;
        }

        if (state.mode === 'continuous') {
            if (state.laidOutThrough < anchor) {
                return false;
            }
            if (state.minimumPublicationHeight <= 0) {
                return true;
            }
            // Page heights are finalized on publication. Measure stable flow directly
            // so a large document can hand off after filling the viewport, not its tail.
            let height = 0;
            for (const page of state.ctx.skeleton.pages) {
                for (const section of page.sections) {
                    let sectionHeight = 0;
                    for (const column of section.columns) {
                        for (let index = column.lines.length - 1; index >= 0; index--) {
                            const line = column.lines[index];
                            if (line.paragraphIndex <= state.stableLaidOutThrough) {
                                sectionHeight = Math.max(sectionHeight, line.top + line.lineHeight);
                                break;
                            }
                        }
                    }
                    height += sectionHeight;
                }
            }
            return height >= state.minimumPublicationHeight;
        }

        // A paginated page is not publishable merely because the edited paragraph
        // has been shaped. Page-level vertical alignment and pagination depend on
        // every block that still fits on that physical page. Wait until layout has
        // crossed the previous complete page boundary and stabilized the caret's
        // block so the published page can resolve the post-edit selection instead
        // of exposing only the paragraph immediately before it.
        if (state.priorityPageEnd != null) {
            const requiredOffset = Math.max(
                anchor,
                state.priorityPageEnd,
                state.invalidation?.newEnd ?? anchor
            );
            if (
                state.stableLaidOutThrough < requiredOffset ||
                state.ctx.skeleton.pages.length <= Math.max(state.stablePageCount + 1, state.priorityPageIndex + 1)
            ) {
                return false;
            }
            // The edit moved the caret onto a later page that is still laid out: publishing it would finalize it
            // while lines still come onto it (the page ended after the lines it had, and the next one started there).
            const anchorPageIndex = this._findPublishablePriorityPageIndex(state);
            return anchorPageIndex < state.ctx.skeleton.pages.length - 1;
        }

        // A fresh Worker mount can resume at an anchor beyond the first page.
        // Publishing its still-open page finalizes the available section height
        // to the content height and pushes subsequent blocks onto an extra page.
        if (state.stableLaidOutThrough < anchor || state.ctx.skeleton.pages.length < 2) {
            return false;
        }
        const anchorPageIndex = this._findPublishablePriorityPageIndex(state);
        return anchorPageIndex >= 0 && anchorPageIndex < state.ctx.skeleton.pages.length - 1;
    }

    private _tryReuseInteractionPageTail(
        state: IIncrementalLayoutState,
        paragraphNode: DataStreamTreeNode
    ): boolean {
        const candidate = state.interactionPageTail;
        if (candidate == null || paragraphNode.endIndex !== candidate.anchorEnd) {
            return false;
        }

        state.interactionPageTail = null;
        const currentPage = state.ctx.skeleton.pages[state.priorityPageIndex];
        const currentSection = currentPage?.sections[0];
        const currentColumn = currentSection?.columns[0];
        if (
            currentPage == null ||
            currentPage.sections.length !== 1 ||
            currentSection?.columns.length !== 1 ||
            currentColumn == null ||
            currentPage.skeDrawings.size > 0 ||
            currentPage.skeTables.size > 0 ||
            currentPage.skeColumnGroups.size > 0
        ) {
            return false;
        }

        const shiftedPreviousPage = clonePageFlowForShift(candidate.previousPage);
        shiftPageCharacterOffsets(
            shiftedPreviousPage,
            candidate.pageEnd - getLastBodyFlowCharIndex(candidate.previousPage)
        );
        const previousSection = shiftedPreviousPage.sections[0];
        const previousColumn = previousSection?.columns[0];
        if (shiftedPreviousPage.sections.length !== 1 || previousSection?.columns.length !== 1 || previousColumn == null) {
            return false;
        }

        const currentAnchorLines = currentColumn.lines.filter((line) => line.paragraphIndex === candidate.anchorEnd);
        const previousAnchorLines = previousColumn.lines.filter((line) => line.paragraphIndex === candidate.anchorEnd);
        const originalPreviousColumn = candidate.previousPage.sections[0]?.columns[0];
        const originalPreviousAnchorLines = originalPreviousColumn?.lines.filter(
            (line) => line.paragraphIndex === candidate.previousAnchorEnd
        ) ?? [];
        if (currentAnchorLines.length === 0 || currentAnchorLines.length !== previousAnchorLines.length) {
            return false;
        }

        // An edit with a clean start ends as calculate(): the paragraph has the very geometry it had, to the bit.
        const exact = state.cleanStart != null;
        const same = exact ? (left: number, right: number) => left === right : isSameLayoutMetric;
        const hasSameLineGeometry = currentAnchorLines.every((line, index) => {
            const previousLine = previousAnchorLines[index];
            if (exact && (
                line.lineHeight !== previousLine.lineHeight ||
                line.marginBottom !== previousLine.marginBottom ||
                line.spaceBelowApply !== previousLine.spaceBelowApply ||
                (line.bullet == null) !== (originalPreviousAnchorLines[index]?.bullet == null)
            )) {
                return false;
            }
            return same(line.top, previousLine.top) &&
                same(line.contentHeight, previousLine.contentHeight) &&
                same(line.paddingTop, previousLine.paddingTop) &&
                same(line.paddingBottom, previousLine.paddingBottom) &&
                same(line.marginTop, previousLine.marginTop) &&
                same(
                    line.lineHeight - line.marginBottom,
                    previousLine.lineHeight - previousLine.marginBottom
                );
        });
        if (!hasSameLineGeometry) {
            return false;
        }

        // An exact reuse leaves the ascent and descent of the lines to the end of the layout, as calculate() does.
        const linesToCopy = exact ? 0 : currentAnchorLines.length;
        for (let index = 0; index < linesToCopy; index++) {
            currentAnchorLines[index].asc = previousAnchorLines[index].asc;
            currentAnchorLines[index].dsc = previousAnchorLines[index].dsc;
            if (originalPreviousAnchorLines[index]?.bullet == null) {
                delete currentAnchorLines[index].bullet;
            }
        }

        const currentLastAnchorLine = currentAnchorLines[currentAnchorLines.length - 1];
        const previousLastAnchorLine = previousAnchorLines[previousAnchorLines.length - 1];
        currentLastAnchorLine.lineHeight = previousLastAnchorLine.lineHeight;
        currentLastAnchorLine.marginBottom = previousLastAnchorLine.marginBottom;
        currentLastAnchorLine.spaceBelowApply = previousLastAnchorLine.spaceBelowApply;

        const suffixLines = previousColumn.lines.filter((line) => line.paragraphIndex > candidate.anchorEnd);
        for (const line of suffixLines) {
            line.parent = currentColumn;
            currentColumn.lines.push(line);
        }
        const previousSkeleton = candidate.previousSkeleton;
        const previousPageEnd = getLastBodyFlowCharIndex(candidate.previousPage);
        for (const [segmentId, anchors] of previousSkeleton.drawingAnchor ?? []) {
            let targetAnchors = state.ctx.skeletonResourceReference.drawingAnchor?.get(segmentId);
            if (targetAnchors == null) {
                targetAnchors = new Map();
                state.ctx.skeletonResourceReference.drawingAnchor?.set(segmentId, targetAnchors);
            }
            for (const [paragraphIndex, anchor] of anchors) {
                if (paragraphIndex <= candidate.previousAnchorEnd || paragraphIndex > previousPageEnd) {
                    continue;
                }
                const currentParagraphIndex = mapPreviousOffsetToCurrent(
                    paragraphIndex,
                    state.invalidation ?? undefined
                );
                targetAnchors.set(
                    currentParagraphIndex,
                    {
                        ...anchor,
                        paragraphIndex: currentParagraphIndex,
                        elements: suffixLines.filter((line) => line.paragraphIndex === currentParagraphIndex),
                    }
                );
            }
        }
        currentColumn.ed = previousColumn.ed;
        currentColumn.height = previousColumn.height;
        currentColumn.isFull = previousColumn.isFull;
        currentSection.ed = previousSection.ed;
        currentSection.height = previousSection.height;
        currentPage.ed = shiftedPreviousPage.ed;
        currentPage.height = shiftedPreviousPage.height;
        copyPageBoundaryMetadata(currentPage, shiftedPreviousPage);

        state.interactionPageComplete = true;
        state.interactionWindowComplete = candidate.terminal;
        state.laidOutThrough = Math.max(state.laidOutThrough, candidate.pageEnd);
        state.stableLaidOutThrough = Math.max(state.stableLaidOutThrough, candidate.pageEnd);
        state.processedBlockCount = candidate.terminal ? candidate.resumeBlockIndex : candidate.nextBlockIndex;
        state.layoutAnchor = null;

        const sections = state.ctx.viewModel.getChildren();
        if (candidate.terminal) {
            state.sectionIndex = candidate.resumeSectionIndex;
            state.paragraphIndex = candidate.resumeParagraphIndex;
            state.interactionWindowResume = {
                anchorEnd: candidate.anchorEnd,
                pageEnd: candidate.pageEnd,
                processedBlockCount: candidate.resumeBlockIndex,
                sectionIndex: candidate.resumeSectionIndex,
                paragraphIndex: candidate.resumeParagraphIndex,
            };
            return true;
        }
        if (candidate.nextSectionIndex >= sections.length) {
            this._finishIncrementalLayout(state);
            return true;
        }

        const sectionChanged = state.sectionIndex !== candidate.nextSectionIndex;
        state.sectionIndex = candidate.nextSectionIndex;
        state.paragraphIndex = candidate.nextParagraphIndex;
        if (sectionChanged) {
            state.sectionInitialized = false;
            state.sectionBreakConfig = null;
        } else if (state.sectionBreakConfig != null) {
            const nextPage = createSkeletonPage(
                state.ctx,
                state.sectionBreakConfig,
                state.ctx.skeletonResourceReference,
                getNextSkeletonPageNumber(candidate.previousPage, state.sectionBreakConfig)
            );
            const previousNextPage = candidate.previousSkeleton.pages[state.priorityPageIndex + 1];
            if (previousNextPage != null) {
                copyPageBoundaryMetadata(nextPage, previousNextPage);
            }
            state.ctx.skeleton.pages.push(nextPage);
        }
        return true;
    }

    private _prepareIncrementalHyphenation(state: IIncrementalLayoutState): boolean {
        if (!state.waitForHyphenationPatterns) {
            return true;
        }
        if (state.hyphenationError != null) {
            const error = state.hyphenationError;
            this.cancelIncrementalLayout(state.generation);
            throw error;
        }
        if (state.pendingHyphenation != null) {
            return false;
        }
        const { ctx } = state;
        const section = ctx.viewModel.getChildren()[state.sectionIndex];
        if (section == null) {
            return true;
        }
        const config = state.sectionBreakConfig ?? prepareSectionBreakConfig(ctx, state.sectionIndex);
        if (config.autoHyphenation !== BooleanNumber.TRUE) {
            return true;
        }
        const pending: Promise<void>[] = [];
        const prepareNode = (node: DataStreamTreeNode, viewModel: DocumentViewModel): void => {
            if (state.preparedHyphenationNodes.has(node)) {
                return;
            }
            const previousPendingCount = pending.length;
            if (node.nodeType === DataStreamTreeNodeType.PARAGRAPH) {
                const paragraph = viewModel.getParagraph(node.endIndex);
                const snapshot = viewModel.getSnapshot();
                const style = resolveDocumentParagraphStyle(snapshot.documentStyle, paragraph?.paragraphStyle, {
                    styles: snapshot.styles,
                    paragraphStyleId: paragraph?.styleId,
                });
                const lang = getHyphenationLanguage(ctx, node.content ?? '', style, config);
                if (lang !== Lang.UNKNOWN && !ctx.hyphen.hasPattern(lang)) {
                    pending.push(ctx.hyphen.loadPattern(lang));
                }
            }
            for (const child of node.children) {
                prepareNode(child, viewModel);
            }
            if (pending.length === previousPendingCount) {
                state.preparedHyphenationNodes.add(node);
            }
        };
        // Page creation shapes headers/footers synchronously, including in tables.
        for (const [ids, models] of [
            [config.headerIds, config.headerTreeMap],
            [config.footerIds, config.footerTreeMap],
        ] as const) {
            for (const id of Object.values(ids ?? {})) {
                const model = models?.get(id);
                for (const node of model?.getChildren() ?? []) {
                    prepareNode(node, model!);
                }
            }
        }
        const paragraph = section.children[state.paragraphIndex];
        if (paragraph != null) {
            prepareNode(paragraph, ctx.viewModel);
        }
        if (pending.length === 0) {
            return true;
        }
        // Both executors yield before publishing geometry with a missing rule set.
        // Only the current block is prepared; already loaded languages stay synchronous.
        state.pendingHyphenation = Promise.all(pending).then(() => {
            state.pendingHyphenation = null;
        }, (error: unknown) => {
            state.pendingHyphenation = null;
            state.hyphenationError = error instanceof Error ? error : new Error(String(error));
        });
        return false;
    }

    private _advanceIncrementalLayout(state: IIncrementalLayoutState): void {
        const { ctx } = state;

        if (state.interactionWindowResume != null) {
            this._resumeAfterSealedInteractionPage(state);
        }

        if (!this._prepareIncrementalHyphenation(state)) {
            return;
        }

        if (state.cleanStart?.pendingRowBuild != null) {
            // An edit that starts between two rows of a table: its slices from that row first.
            const build = state.cleanStart.pendingRowBuild;
            const complete = stepTableSkeletonsBuild(build);
            if (!complete && build.rowIndex !== state.tablePreviewRow) {
                state.tablePreviewRow = build.rowIndex;
                this._tryPublishTableCaretPage(state, build);
            }
            if (complete) {
                state.cleanStart.pendingRowBuild = null;
                if (!build.result?.skeTables.length || !this._resumedTableBuildHolds(build)) {
                    this._restartWholeLayout(state);
                } else {
                    ctx.resumeTableSlices = { tableStart: build.tableNode.startIndex, slices: build.result.skeTables };
                }
            }
            return;
        }

        if (state.pendingSlicedTableBuild != null) {
            if (!stepTableSkeletonsBuild(state.pendingSlicedTableBuild)) {
                return;
            }

            const pending = state.pendingSlicedTableBuild;
            if (pending.result != null) {
                cachePrecomputedSlicedTableSkeletons(
                    ctx,
                    pending.tableNode,
                    pending.availableHeight,
                    pending.result,
                    pending.keptWithParagraph
                );
            }
            if (state.pendingParagraphCheckpoint != null) {
                const tableAnchors = ctx.skeletonResourceReference.drawingAnchor?.get(pending.table.tableId);
                const checkpoint = state.pendingParagraphCheckpoint;
                // The lists of the cells laid out in slices count on, as in calculate(), where the slices are laid out
                // inside the paragraph: kept when the paragraph had not counted anything before its table.
                const lists = checkpoint.listsAtDefer === getListLevelSignature(checkpoint.skeListLevel)
                    ? new Map([...ctx.skeletonResourceReference.skeListLevel ?? []].map(([key, levels]) => [key, Array.from(levels, (level) => [...(level ?? [])])]))
                    : null;
                const clearedAnchors = getDrawingAnchorClearCount(ctx.skeletonResourceReference.drawingAnchor) !== checkpoint.drawingAnchorClears;
                this._restoreIncrementalParagraphCheckpoint(ctx, checkpoint);
                if (clearedAnchors) {
                    // calculate() lays the slices out inside the paragraph: a layout of a cell that cleared the
                    // anchors of the drawings (resetContext) cleared them for the paragraphs before, and they stay so.
                    ctx.skeletonResourceReference.drawingAnchor?.clear();
                }
                if (lists != null) {
                    const target = ctx.skeletonResourceReference.skeListLevel!;
                    target.clear();
                    for (const [key, levels] of lists) {
                        target.set(key, levels);
                    }
                }
                // Restore the enclosing paragraph, not the completed table's
                // newly paginated anchors with its old unbounded measurements.
                if (tableAnchors != null) {
                    ctx.skeletonResourceReference.drawingAnchor?.set(pending.table.tableId, tableAnchors);
                }
            }
            state.pendingSlicedTableBuild = null;
            state.pendingParagraphCheckpoint = null;
            return;
        }

        const sections = ctx.viewModel.getChildren();

        if (state.sectionIndex >= sections.length) {
            this._finishIncrementalLayout(state);
            return;
        }

        const sectionNode = sections[state.sectionIndex];
        if (!state.sectionInitialized) {
            this._initializeIncrementalSection(state, sectionNode);
        }

        const sectionBreakConfig = state.sectionBreakConfig;
        const curSkeletonPage = getLastPage(ctx.skeleton.pages);
        if (sectionBreakConfig == null || curSkeletonPage == null) {
            throw new Error('Incremental document layout failed to initialize a section page.');
        }

        const paragraphNode = sectionNode.children[state.paragraphIndex];
        const tableNode = paragraphNode && !ctx.viewModel.getCollapsedHeadingAtOffset(paragraphNode.startIndex) && paragraphNode.children.length === 1 &&
            paragraphNode.children[0].nodeType === DataStreamTreeNodeType.TABLE
            ? paragraphNode.children[0]
            : null;
        const resumedTable = tableNode != null && ctx.resumeTableSlices?.tableStart === tableNode.startIndex;
        const plan = state.cleanStart?.tablePlan;
        if (plan != null && tableNode != null && paragraphNode != null && !resumedTable && plan.tableStart === tableNode.startIndex) {
            // The table of the edit on the page of the start: from the row of the edit, its first slice holding the rows
            // before it as the layout before finished them; the blocks before it are laid out on the page.
            state.cleanStart!.tablePlan = null;
            recordBodyBlockState(ctx, paragraphNode);
            ctx.recordedBodyBlock = paragraphNode.startIndex;
            const states = ctx.bodyBlockStates;
            if (states != null) {
                if (plan.rows.rollbacks != null) {
                    states.tableListRollbacks.set(plan.tableStart, new Set(plan.rows.rollbacks));
                }
                for (const [map, rows] of [[states.tableRows, plan.rows.starts], [states.tableRowLists, plan.rows.lists], [states.tableRowMeasures, plan.rows.measures]] as const) {
                    if (rows != null) {
                        (map as Map<number, Map<number, unknown>>).set(plan.tableStart, new Map(rows as Map<number, unknown>));
                    }
                }
            }
            const paragraphs = new Map((ctx.viewModel.getBody()?.paragraphs ?? []).map((paragraph) => [paragraph.startIndex, paragraph]));
            const levels = ctx.skeletonResourceReference.skeListLevel;
            levels?.clear();
            for (const [listId, items] of plan.lists) {
                levels?.set(listId, items.map((level) => level == null
                    ? []
                    : [{ paragraph: (paragraphs.get(level[0]) ?? { startIndex: level[0] }) as IParagraphList['paragraph'], bullet: JSON.parse(JSON.stringify(level[1])) }]));
            }
            const build = startTableSkeletonsBuildFromRow(ctx, curSkeletonPage, ctx.viewModel, tableNode, sectionBreakConfig, plan.tableRow, curSkeletonPage, plan.sliceRows);
            if (build == null) {
                this._restartWholeLayout(state);
                return;
            }
            // the table is laid out in slices when its rows measured whole pass the room of a page
            build.wholeHeightAbove = curSkeletonPage.pageHeight - curSkeletonPage.marginTop - curSkeletonPage.marginBottom;
            if (plan.wholeRowsAhead) {
                this._measureWholeRowsAhead(ctx, build, plan.listTruncations);
            }
            state.cleanStart!.pendingRowBuild = build;
            return;
        }
        if (tableNode != null && !resumedTable && state.pendingTableBuild == null && paragraphNode != null) {
            // The state before the block, as calculate() writes it down: before the table is measured whole, which
            // calculate() does inside the block (the lists of its cells count from there).
            recordBodyBlockState(ctx, paragraphNode);
            ctx.recordedBodyBlock = paragraphNode.startIndex;
        }
        if (tableNode != null && !resumedTable) {
            state.pendingTableBuild ??= startTableSkeletonBuild(
                ctx,
                curSkeletonPage,
                ctx.viewModel,
                tableNode,
                sectionBreakConfig
            );
            if (state.pendingTableBuild != null && !stepTableSkeletonBuild(state.pendingTableBuild)) {
                return;
            }
            if (state.pendingTableBuild != null) {
                const tableSkeleton = state.pendingTableBuild.tableSkeleton;
                cachePrecomputedTableSkeleton(
                    ctx,
                    tableNode,
                    tableSkeleton
                );
            }
        }

        const checkpoint = tableNode == null || resumedTable || state.mode !== 'paginated'
            ? null
            : this._captureIncrementalParagraphCheckpoint(ctx, curSkeletonPage);
        if (checkpoint != null) {
            ctx.deferSlicedTableLayout = (request) => {
                const pending = startTableSkeletonsBuild(
                    ctx,
                    request.curPage,
                    request.viewModel,
                    request.tableNode,
                    request.sectionBreakConfig,
                    request.availableHeight
                );
                if (pending == null) {
                    return false;
                }

                state.pendingSlicedTableBuild = pending;
                state.pendingParagraphCheckpoint = checkpoint;
                checkpoint.listsAtDefer = getListLevelSignature(ctx.skeletonResourceReference.skeListLevel);
                return true;
            };
        }

        let result: ReturnType<typeof dealWithSection>;
        try {
            result = dealWithSection(
                ctx,
                ctx.viewModel,
                sectionNode,
                curSkeletonPage,
                sectionBreakConfig,
                state.layoutAnchor,
                {
                    startParagraphIndex: state.paragraphIndex,
                    maxParagraphs: 1,
                }
            );
        } finally {
            ctx.deferSlicedTableLayout = undefined;
        }

        if (state.pendingSlicedTableBuild != null) {
            // The provisional paragraph result is discarded. The deferred table
            // calculation continues from the exact split point on later slices.
            return;
        }

        state.pendingTableBuild = null;

        const lastPage = getLastPage(ctx.skeleton.pages);
        if (result.pages[0] === lastPage) {
            result.pages.shift();
        }
        ctx.skeleton.pages.push(...result.pages);

        state.paragraphIndex = result.nextParagraphIndex;
        // The anchor only selects the first block of a resumed section. Keeping it
        // would reset dealWithSection to that same block on every later slice.
        state.layoutAnchor = null;
        const previouslyLaidOutThrough = state.laidOutThrough;
        state.laidOutThrough = Math.max(state.laidOutThrough, paragraphNode?.endIndex ?? -1);
        if (paragraphNode != null) {
            // Laying out the current block finalizes the previous block's collapsed
            // spacing. The current block remains an unstable continuation boundary
            // until its successor has been laid out.
            state.stableLaidOutThrough = Math.max(state.stableLaidOutThrough, previouslyLaidOutThrough);
            state.processedBlockCount++;
        }

        if (ctx.isDirty) {
            this._restartDirtyIncrementalLayout(state);
            return;
        }

        if (paragraphNode != null && this._tryReuseInteractionPageTail(state, paragraphNode)) {
            return;
        }

        if (state.cleanStart != null && this._tryConvergeAtCleanStart(state)) {
            return;
        }

        // the block the layout lays out next, under what its page holds already: the page of the layout before that
        // holds it under the same content is this page (_tryConvergeAtCleanStart, midPage)
        const nextBlock = result.complete ? null : sectionNode.children[state.paragraphIndex];
        if (state.cleanStart != null && nextBlock != null && state.mode === 'paginated' && this._tryConvergeAtCleanStart(state, nextBlock)) {
            return;
        }

        if (result.complete) {
            ctx.endnoteLayout?.finishSection(ctx.skeleton.pages, state.sectionIndex, sectionBreakConfig);
            const nextColumnProperties = state.sectionIndex + 1 < sections.length
                ? prepareSectionBreakConfig(ctx, state.sectionIndex + 1).columnProperties ?? []
                : [];
            if (
                sectionBreakConfig.sectionTypeNext === SectionType.CONTINUOUS &&
                (sectionBreakConfig.columnProperties?.length ?? 0) > 0 &&
                !hasSameColumnGeometry(sectionBreakConfig.columnProperties!, nextColumnProperties)
            ) {
                const completedPage = getLastPage(ctx.skeleton.pages);
                if (completedPage != null) {
                    balanceFinalContinuousColumnSection(completedPage);
                }
            }
            state.sectionIndex++;
            state.paragraphIndex = 0;
            state.sectionInitialized = false;
            state.sectionBreakConfig = null;
            state.layoutAnchor = null;
            state.pendingTableBuild = null;
            state.pendingSlicedTableBuild = null;
            state.pendingParagraphCheckpoint = null;
        }

        if (state.sectionIndex >= sections.length) {
            this._finishIncrementalLayout(state);
        }
    }

    private _resumeAfterSealedInteractionPage(state: IIncrementalLayoutState): void {
        const resume = state.interactionWindowResume;
        if (resume == null) {
            return;
        }
        state.interactionWindowResume = null;
        state.interactionWindowComplete = false;
        state.interactionPageComplete = false;

        const page = state.ctx.skeleton.pages[state.priorityPageIndex];
        const section = page?.sections[0];
        const column = section?.columns[0];
        if (page == null || section == null || column == null) {
            return;
        }
        const firstSuffixLine = column.lines.findIndex((line) => line.paragraphIndex > resume.anchorEnd);
        if (firstSuffixLine >= 0) {
            column.lines.splice(firstSuffixLine);
        }
        const anchorLine = column.lines.at(-1);
        if (anchorLine != null) {
            anchorLine.lineHeight = Math.max(0, anchorLine.lineHeight - anchorLine.marginBottom);
            anchorLine.marginBottom = 0;
        }
        column.ed = resume.anchorEnd;
        column.isFull = false;
        section.ed = resume.anchorEnd;
        page.ed = resume.anchorEnd;
        for (const anchors of state.ctx.skeletonResourceReference.drawingAnchor?.values() ?? []) {
            for (const paragraphIndex of anchors.keys()) {
                if (paragraphIndex > resume.anchorEnd && paragraphIndex <= resume.pageEnd) {
                    anchors.delete(paragraphIndex);
                }
            }
        }
        state.sectionIndex = resume.sectionIndex;
        state.paragraphIndex = resume.paragraphIndex;
        state.processedBlockCount = resume.processedBlockCount;
        state.laidOutThrough = resume.anchorEnd;
        state.stableLaidOutThrough = Math.min(state.stableLaidOutThrough, resume.anchorEnd);
    }

    private _captureIncrementalParagraphCheckpoint(
        ctx: ILayoutContext,
        currentPage: IDocumentSkeletonPage
    ): IIncrementalParagraphCheckpoint {
        const pageIndex = ctx.skeleton.pages.indexOf(currentPage);
        if (pageIndex < 0) {
            throw new Error('Cannot checkpoint a page outside the active document skeleton.');
        }

        const copy = clonePageFlowForPublish(currentPage);
        copyMovedLinesMark(currentPage, copy);
        return {
            pageIndex,
            drawingAnchorClears: getDrawingAnchorClearCount(ctx.skeletonResourceReference.drawingAnchor),
            page: copy,
            source: currentPage,
            storyPageCreationCount: ctx.storyPageCreations?.length,
            skeHeaders: new Map(
                [...ctx.skeleton.skeHeaders].map(([key, pages]) => [key, new Map(pages)])
            ),
            skeFooters: new Map(
                [...ctx.skeleton.skeFooters].map(([key, pages]) => [key, new Map(pages)])
            ),
            skeListLevel: new Map(
                [...ctx.skeletonResourceReference.skeListLevel!].map(([key, levels]) => [
                    key,
                    Array.from(levels, (level) => [...(level ?? [])]),
                ])
            ),
            drawingAnchor: new Map(
                [...ctx.skeletonResourceReference.drawingAnchor!].map(([key, anchors]) => [
                    key,
                    new Map([...anchors].map(([index, anchor]) => [
                        index,
                        { ...anchor, elements: [...anchor.elements] },
                    ])),
                ])
            ),
            layoutStartPointer: { ...ctx.layoutStartPointer },
            isDirty: ctx.isDirty,
            floatObjectsCache: new Map(
                [...ctx.floatObjectsCache].map(([key, value]) => [key, { ...value }])
            ),
            paragraphConfigCache: new Map(
                [...ctx.paragraphConfigCache].map(([key, configs]) => [
                    key,
                    new Map([...configs].map(([index, config]) => [index, { ...config }])),
                ])
            ),
            sectionBreakConfigCache: new Map(ctx.sectionBreakConfigCache),
            paragraphsOpenNewPage: new Set(ctx.paragraphsOpenNewPage),
            paginationMetrics: ctx.paginationMetrics == null ? undefined : { ...ctx.paginationMetrics },
        };
    }

    private _restoreIncrementalParagraphCheckpoint(
        ctx: ILayoutContext,
        checkpoint: IIncrementalParagraphCheckpoint
    ): void {
        const replaceMap = <K, V>(target: Map<K, V>, source: Map<K, V>) => {
            target.clear();
            for (const [key, value] of source) {
                target.set(key, value);
            }
        };

        ctx.skeleton.pages.splice(
            checkpoint.pageIndex,
            ctx.skeleton.pages.length - checkpoint.pageIndex,
            checkpoint.page
        );
        checkpoint.page.parent = ctx.skeleton;
        // The pages the discarded attempt made are not pages of the document; the copy stands for the page it copied.
        if (ctx.storyPageCreations != null && checkpoint.storyPageCreationCount != null) {
            ctx.storyPageCreations.length = checkpoint.storyPageCreationCount;
            for (const creation of ctx.storyPageCreations) {
                if (creation.page === checkpoint.source) {
                    creation.page = checkpoint.page;
                    setStoryPageCreation(checkpoint.page, creation);
                }
            }
        }
        replaceMap(ctx.skeleton.skeHeaders, checkpoint.skeHeaders);
        replaceMap(ctx.skeleton.skeFooters, checkpoint.skeFooters);
        replaceMap(ctx.skeletonResourceReference.skeListLevel!, checkpoint.skeListLevel);
        replaceMap(ctx.skeletonResourceReference.drawingAnchor!, checkpoint.drawingAnchor);

        for (const key of Object.keys(ctx.layoutStartPointer)) {
            delete ctx.layoutStartPointer[key];
        }
        Object.assign(ctx.layoutStartPointer, checkpoint.layoutStartPointer);
        ctx.isDirty = checkpoint.isDirty;
        replaceMap(ctx.floatObjectsCache, checkpoint.floatObjectsCache);
        replaceMap(ctx.paragraphConfigCache, checkpoint.paragraphConfigCache);
        replaceMap(ctx.sectionBreakConfigCache, checkpoint.sectionBreakConfigCache);
        ctx.paragraphsOpenNewPage.clear();
        for (const paragraphIndex of checkpoint.paragraphsOpenNewPage) {
            ctx.paragraphsOpenNewPage.add(paragraphIndex);
        }
        ctx.paginationMetrics = checkpoint.paginationMetrics == null
            ? undefined
            : { ...checkpoint.paginationMetrics };
    }

    private _initializeIncrementalSection(
        state: IIncrementalLayoutState,
        sectionNode: ReturnType<DocumentViewModel['getChildren']>[number]
    ): void {
        const { ctx } = state;
        const { skeleton, skeletonResourceReference, viewModel } = ctx;
        const allSkeletonPages = skeleton.pages;
        const sectionBreakConfig = prepareSectionBreakConfig(ctx, state.sectionIndex);
        const {
            sectionType,
            columnProperties,
            columnSeparatorType,
            pageNumberStart = 1,
            evenAndOddHeaders,
        } = sectionBreakConfig;
        const explicitPageNumberStart = viewModel.getSectionBreak(sectionNode.endIndex)?.pageNumberStart;
        const layoutAnchor = state.layoutAnchor;
        // Modern documents have one logical flow. Imported legacy section
        // metadata must append to that flow instead of creating physical page
        // fragments. Keep the anchored first section on its established restore
        // path; after the anchor is consumed, subsequent sections are continuous.
        const effectiveSectionType = state.mode === 'continuous' && layoutAnchor == null
            ? SectionType.CONTINUOUS
            : getEffectiveSectionType(sectionType);

        let curSkeletonPage = getLastPage(allSkeletonPages);
        let reuseNextColumn = false;

        sectionBreakConfig.pageNumberStart = getSectionPageNumberStart(ctx, state.sectionIndex, curSkeletonPage, sectionBreakConfig);

        ctx.sectionBreakConfigCache.set(sectionNode.endIndex, sectionBreakConfig);

        if (
            effectiveSectionType === SectionType.NEXT_COLUMN &&
            layoutAnchor == null &&
            curSkeletonPage != null &&
            hasCompatiblePageGeometry(curSkeletonPage, sectionBreakConfig)
        ) {
            this._updateLaidOutBlockIndex(state, allSkeletonPages);
            reuseNextColumn = this._addNewSectionByNextColumn(
                curSkeletonPage,
                columnProperties!,
                columnSeparatorType!
            );
        }

        const reuseExplicitPageBreak =
            layoutAnchor == null &&
            (effectiveSectionType === SectionType.NEXT_PAGE || effectiveSectionType === SectionType.CONTINUOUS) &&
            curSkeletonPage?.breakType === BreakType.PAGE &&
            hasOnlyExplicitPageBoundaryMarkers(curSkeletonPage);
        const hasCompatibleContinuousPage =
            effectiveSectionType === SectionType.CONTINUOUS &&
            !reuseExplicitPageBreak &&
            curSkeletonPage != null &&
            hasCompatiblePhysicalPage(curSkeletonPage, sectionBreakConfig);
        if (hasCompatibleContinuousPage) {
            this._updateLaidOutBlockIndex(state, allSkeletonPages);
        }

        if (
            hasCompatibleContinuousPage &&
            curSkeletonPage != null &&
            (layoutAnchor != null || hasAvailableContinuousSectionSpace(curSkeletonPage))
        ) {
            if (layoutAnchor != null) {
                this._restoreContinuousSection(curSkeletonPage, columnProperties!, columnSeparatorType!);
            } else {
                this._addNewSectionByContinuous(curSkeletonPage, columnProperties!, columnSeparatorType!);
            }
        } else if (!reuseNextColumn && (layoutAnchor == null || curSkeletonPage == null)) {
            const previousSkeletonPage = allSkeletonPages[allSkeletonPages.length - 2];
            const reuseOverflowedSectionBoundary =
                effectiveSectionType === SectionType.NEXT_PAGE &&
                curSkeletonPage?.breakType === BreakType.SECTION &&
                previousSkeletonPage?.sectionId === curSkeletonPage.sectionId &&
                hasOnlyExplicitPageBoundaryMarkers(curSkeletonPage);
            const reuseBoundaryPage = reuseExplicitPageBreak || reuseOverflowedSectionBoundary;
            let nextPageNumber = reuseBoundaryPage
                ? explicitPageNumberStart ?? curSkeletonPage.pageNumber
                : curSkeletonPage == null
                    ? pageNumberStart
                    : explicitPageNumberStart ?? getNextSkeletonPageNumber(curSkeletonPage, sectionBreakConfig);
            if (reuseBoundaryPage) {
                allSkeletonPages.pop();
            }
            if (
                curSkeletonPage != null &&
                effectiveSectionType === SectionType.NEXT_PAGE &&
                explicitPageNumberStart != null &&
                evenAndOddHeaders === BooleanNumber.TRUE &&
                (allSkeletonPages.length + 1) % 2 !== explicitPageNumberStart % 2
            ) {
                allSkeletonPages.push(createSkeletonPage(
                    ctx,
                    { ...sectionBreakConfig, headerIds: {}, footerIds: {} },
                    skeletonResourceReference,
                    curSkeletonPage.pageNumber + 1
                ));
            }
            if (
                curSkeletonPage != null &&
                (effectiveSectionType === SectionType.EVEN_PAGE || effectiveSectionType === SectionType.ODD_PAGE) &&
                !isTargetPageParity(nextPageNumber, effectiveSectionType)
            ) {
                const fillerPage = createSkeletonPage(
                    ctx,
                    { ...sectionBreakConfig, headerIds: {}, footerIds: {} },
                    skeletonResourceReference,
                    nextPageNumber
                );
                allSkeletonPages.push(fillerPage);
                nextPageNumber++;
            }
            // The first page of a continuing section can have any printed number.
            sectionBreakConfig.pageNumberStart = nextPageNumber;
            curSkeletonPage = createSkeletonPage(
                ctx,
                sectionBreakConfig,
                skeletonResourceReference,
                nextPageNumber
            );
            allSkeletonPages.push(curSkeletonPage);
        }

        state.sectionBreakConfig = sectionBreakConfig;
        state.sectionInitialized = true;

        if (layoutAnchor != null) {
            state.paragraphIndex = 0;
            for (let index = 0; index < sectionNode.children.length; index++) {
                if (sectionNode.children[index].endIndex === layoutAnchor) {
                    state.paragraphIndex = index;
                    break;
                }
            }
        }
    }

    /**
     * After an edit, the layout meets the layout before it at a clean start of both (layout-map.ts): a page that begins
     * at the same block (offsets shifted by the edit) with the same data, the page before it ending there, nothing
     * going on from it, no line moved across their boundary. From there the pages of the layout before are the
     * pages of this one: they are taken with their offsets shifted, and the layout ends.
     */
    private _tryConvergeAtCleanStart(state: IIncrementalLayoutState, midPage?: DataStreamTreeNode): boolean {
        const clean = state.cleanStart!;
        const invalidation = state.fieldPassInvalidation ?? state.invalidation;
        const previous = state.fieldPassBase ?? state.publicationBaseSkeleton;
        const { ctx } = state;
        const pages = ctx.skeleton.pages;
        if (invalidation == null || previous == null || previous === ctx.skeleton || pages.length < 2) {
            return false;
        }
        const index = pages.length - 1;
        if (midPage == null ? (clean.checkedPageIndex ?? clean.pageIndex) >= index : (clean.checkedMidPageIndex ?? clean.pageIndex - 1) >= index) {
            return false;
        }
        // The pages before the open one are complete: their offsets are those of the document.
        this._finalizePaginatedPagesForPublication(state, index);
        const before = pages[index - 1];
        const page = pages[index];
        // At the start of the page, or (midPage) at the start of the block the layout lays out next, under what the page
        // holds already.
        const start = midPage == null ? before.ed + 1 : getBlockFlowStart(midPage);
        if (midPage == null && state.laidOutThrough < start) {
            // the first block of the page is not laid out yet: lines can still move onto it
            return false;
        }
        if (midPage == null) {
            clean.checkedPageIndex = index;
        } else if (state.laidOutThrough !== start - 1 || start <= before.ed + 1) {
            return false;
        } else {
            clean.checkedMidPageIndex = index;
        }
        const delta = invalidation.newEnd - invalidation.oldEnd;
        // the pages of the layout before that end before this page cannot meet it any more
        if (midPage == null) {
            this._releasePassedPreviousPages(state, (offset) => (offset >= invalidation.oldEnd ? offset + delta : offset) < start);
        }
        if (start <= invalidation.newEnd) {
            return false;
        }
        const oldStart = start - delta;
        let low = 0;
        let high = previous.pages.length - 1;
        let match = -1;
        while (low <= high) {
            const middle = (low + high) >> 1;
            const candidate = previous.pages[middle];
            if (midPage == null ? candidate.st < oldStart : candidate.ed < oldStart) {
                low = middle + 1;
            } else if (midPage == null ? candidate.st > oldStart : candidate.st >= oldStart && middle > 0 && previous.pages[middle - 1].ed >= oldStart) {
                high = middle - 1;
            } else {
                match = middle;
                break;
            }
        }
        if (match <= 0) {
            return false;
        }
        const old = previous.pages[match];
        const oldBefore = previous.pages[match - 1];
        const blocks = this._getTopLevelBlocks(ctx.viewModel.getChildren());
        const block = blocks.find((entry) => getBlockFlowStart(entry.block) === start);
        const newStates = ctx.bodyBlockStates;
        const oldStates = getBodyBlockStates(previous);
        if (block == null || newStates == null || oldStates == null) {
            return false;
        }
        if (midPage != null) {
            // The page of the layout before holds the block under the same content, and nothing of it depends on the
            // page before the edit: it begins after the edit, its content before the block is that of this page.
            if (old.st <= invalidation.oldEnd || old.st >= oldStart || old.isLayoutPlaceholder ||
                !hasSamePagePrefix(page, before.ed, old, delta, oldStart)) {
                return false;
            }
            // the state before the block, written down as its layout writes it
            recordBodyBlockState(ctx, block.block);
        }
        const newState = newStates.blocks.get(block.block.startIndex);
        const oldState = oldStates.blocks.get(block.block.startIndex - delta);
        const shiftOffset = (offset: number) => (offset >= invalidation.oldEnd ? offset + delta : offset);
        // The paragraphs the layout before counted: those the edit changed in place have their new offsets already.
        const currentParagraphs = new Set(ctx.viewModel.getBody()?.paragraphs ?? []);
        const offsetOf = (paragraph: IParagraphList['paragraph']) =>
            currentParagraphs.has(paragraph as never) ? paragraph.startIndex : shiftOffset(paragraph.startIndex);
        const listOf = (levels: IParagraphList[][] | undefined, shift: boolean) => JSON.stringify(levels?.map((level) => {
            const last = level?.[level.length - 1];
            return last == null ? null : [shift ? offsetOf(last.paragraph) : last.paragraph.startIndex, last.bullet];
        }) ?? null);
        // The lists whose counters differ: the meeting holds when none of them has an item from the meeting on, as no
        // glyph after it reads them (the states after it take the new counters, below).
        const changedLists = (newLists: Map<string, IParagraphList[][]>, oldLists: Map<string, IParagraphList[][]>) => {
            const changed = new Set<string>();
            for (const key of new Set([...newLists.keys(), ...oldLists.keys()])) {
                if (listOf(newLists.get(key), false) !== listOf(oldLists.get(key), true)) {
                    changed.add(key);
                }
            }
            return changed;
        };
        const noCrossing = (target: IDocumentSkeletonPage, next: IDocumentSkeletonPage) =>
            !hasMovedLines(target) && !hasMovedLines(next) &&
            next.sections.length === 1 &&
            !(next.notes ?? []).some((note) => note.continued) &&
            !(next.noteDecorations ?? []).some((decoration) => decoration.kind !== 'separator') &&
            (midPage != null || next.sections[0].columns[0]?.lines[0]?.paragraphBorders == null);
        // The pages after the edit can be as many more or fewer as the edit added or removed: their numbers shift by
        // as many (shown by the fields of their stories, which the end of the layout lays out again), when nothing
        // else on them depends on the number (the parity of the page, a section that restarts the numbering).
        const numberShift = page.pageNumber - old.pageNumber;
        if (numberShift !== 0 && !this._canShiftPageNumbers(previous.pages, match, numberShift, index - match)) {
            return false;
        }
        if (
            newState == null || oldState == null ||
            newState.anchorClears == null || oldState.anchorClears == null ||
            (midPage == null && oldBefore.ed >= old.st) ||
            page.pageNumberStart !== old.pageNumberStart ||
            page.breakType !== old.breakType ||
            (page.isExplicitPageBreak ?? null) !== (old.isExplicitPageBreak ?? null) ||
            (page.isNaturalPageOverflow ?? null) !== (old.isNaturalPageOverflow ?? null) ||
            page.sectionId !== old.sectionId ||
            !noCrossing(before, page) || !noCrossing(oldBefore, old)
        ) {
            return false;
        }
        const deadLists = changedLists(newState.lists, oldState.lists);
        if (deadLists.size > 0 && this._hasListItemsFrom(start, deadLists)) {
            return false;
        }
        // A pass laid out again for its fields shows the stories of its own fields: the pages of the pass before take
        // them, when they take the same frame.
        if (state.fieldPassBase != null && !layoutStoriesOfMetPages(ctx, previous, previous.pages.slice(match), numberShift)) {
            // the frames of its pages depend on the fields: the pass lays the document out to its end
            this._releaseFieldPassBase(state);
            state.cleanStart = undefined;
            return false;
        }
        // The pages of the layout before, from that page: offsets shifted by the edit.
        const tail = previous.pages.slice(match);
        for (const target of tail) {
            shiftPageCharacterOffsets(target, delta);
            target.parent = ctx.skeleton;
            target.pageNumber += numberShift;
        }
        const removed = new Set(pages.splice(index, pages.length - index, ...tail));
        if (ctx.storyPageCreations != null) {
            // the pages laid out again from the start of the met page are not pages of the document
            const kept = ctx.storyPageCreations.filter((creation) => !removed.has(creation.page));
            ctx.storyPageCreations.splice(0, ctx.storyPageCreations.length, ...kept);
        }
        this._pushStoryPageCreations(ctx, tail, numberShift);
        // What the layout before wrote down for the blocks and the rows after: the map of the edited document.
        const paragraphs = new Map((ctx.viewModel.getBody()?.paragraphs ?? []).map((paragraph) => [paragraph.startIndex, paragraph]));
        // the lists without items from the meeting on keep, to the end, the counters they have at the meeting
        const withDeadLists = (lists: Map<string, IParagraphList[][]>, dead: Map<string, IParagraphList[][]>) => {
            for (const key of deadLists) {
                const levels = dead.get(key);
                if (levels == null) {
                    lists.delete(key);
                } else {
                    lists.set(key, levels);
                }
            }
            return lists;
        };
        const shiftLists = (lists: Map<string, IParagraphList[][]>) => new Map([...lists].map(([key, levels]) => [key, levels.map((level) => (level ?? []).map((item) => {
            const offset = offsetOf(item.paragraph);
            return { bullet: item.bullet, paragraph: (paragraphs.get(offset) ?? { ...item.paragraph, startIndex: offset }) as IParagraphList['paragraph'] };
        }))]));
        for (const [offset, value] of oldStates.blocks) {
            if (offset >= block.block.startIndex - delta) {
                newStates.blocks.set(offset + delta, {
                    lists: withDeadLists(shiftLists(value.lists), newState.lists),
                    anchorClears: value.anchorClears == null ? undefined : value.anchorClears - oldState.anchorClears! + newState.anchorClears!,
                });
            }
        }
        for (const [offset, rows] of oldStates.tableRows) {
            if (offset >= start - delta) {
                newStates.tableRows.set(offset + delta, new Map(rows));
            }
        }
        for (const [offset, rows] of oldStates.tableRowMeasures) {
            if (offset >= start - delta) {
                newStates.tableRowMeasures.set(offset + delta, new Map(rows));
            }
        }
        for (const [offset, rows] of oldStates.tableListRollbacks) {
            if (offset >= start - delta) {
                newStates.tableListRollbacks.set(offset + delta, new Set(rows));
            }
        }
        for (const [offset, rows] of oldStates.tableRowLists) {
            if (offset >= start - delta) {
                newStates.tableRowLists.set(offset + delta, new Map([...rows].map(([row, lists]) => [row, withDeadLists(shiftLists(lists), newState.lists)])));
            }
        }
        if (previous.skeListLevel != null && ctx.skeletonResourceReference.skeListLevel != null) {
            // the block met has no item of the dead lists: their counters now are those before it
            const current = new Map(ctx.skeletonResourceReference.skeListLevel);
            const lists = withDeadLists(shiftLists(previous.skeListLevel), current);
            ctx.skeletonResourceReference.skeListLevel.clear();
            for (const [key, levels] of lists) {
                ctx.skeletonResourceReference.skeListLevel.set(key, levels);
            }
        }
        // calculate() ends with the anchors of the drawings recorded since the last layout of a cell cleared them
        // (resetContext): when the layout before cleared them after this page, those it ends with are all of them.
        const anchorsNow = ctx.skeletonResourceReference.drawingAnchor;
        const finalClears = getDrawingAnchorClearCount(previous.drawingAnchor);
        const clearedAfter = finalClears > oldState.anchorClears!;
        if (clearedAfter) {
            anchorsNow?.clear();
        }
        for (const [segmentId, anchors] of previous.drawingAnchor ?? []) {
            if (segmentId !== '' && !clearedAfter) {
                continue;
            }
            const target = anchorsNow?.get(segmentId) ?? new Map();
            for (const [paragraphIndex, anchor] of anchors) {
                if (segmentId !== '') {
                    target.set(paragraphIndex, { ...anchor, elements: [...anchor.elements] });
                } else if (paragraphIndex >= start - delta) {
                    target.set(paragraphIndex + delta, { ...anchor, elements: [...anchor.elements] });
                }
            }
            anchorsNow?.set(segmentId, target);
        }
        setDrawingAnchorClearCount(anchorsNow, newState.anchorClears! + finalClears - oldState.anchorClears!);
        clean.convergedAt = { pageIndex: index, previousPageIndex: match };
        state.laidOutThrough = Math.max(state.laidOutThrough, ...tail.map((target) => target.ed));
        state.sectionIndex = ctx.viewModel.getChildren().length;
        this._finishIncrementalLayout(state);
        return true;
    }

    /**
     * Publishes the page of the caret while the table that holds it is laid out, in the Worker (shared publications):
     * once the slice of the caret is complete (a later slice is laid out), the slices laid out so far are placed on the
     * pages, as the block of the table places them, on a copy of the layout that is then dropped, and the pages up to the
     * caret's are published, those after it as placeholders. The slice of the caret is the one the table ends with when
     * the rows after it are those of the layout before: the width of the table is the one the layout before had, and the
     * rows measured whole (those of the layout before for the rows not measured yet) decide the table as before. The end
     * of the layout publishes those pages again (they are other objects: checkRevisedPages).
     */
    private _tryPublishTableCaretPage(state: IIncrementalLayoutState, build: ISlicedTableSkeletonBuildState): void {
        const { ctx } = state;
        const anchor = state.priorityAnchor;
        const previous = state.publicationBaseSkeleton;
        const sectionNode = ctx.viewModel.getChildren()[state.sectionIndex];
        const config = state.sectionBreakConfig;
        if (
            anchor == null || state.anchorPublished || this._isolateIncrementalPublications || state.mode !== 'paginated' ||
            ctx.fieldCountCandidates != null || previous == null || sectionNode == null || config == null ||
            sectionNode.children[state.paragraphIndex]?.children[0] !== build.tableNode
        ) {
            return;
        }
        const first = getResumedTableFirstSlice(build);
        const built = build.skeTables.slice(first);
        if (built.length < 2) {
            return;
        }
        const holds = (lines: IDocumentSkeletonLine[]) => lines.some((line) => line.st <= anchor && anchor <= line.ed);
        const cellHolds = (cell: IDocumentSkeletonPage): boolean => cell.sections.some((section) => section.columns.some((column) => holds(column.lines))) ||
            [...cell.skeTables.values()].some((table) => table.rows.some((row) => row.cells.some(cellHolds)));
        const caretSlice = built.slice(0, -1).findIndex((slice) => slice.rows.some((row) => !row.isRepeatRow && row.cells.some(cellHolds)));
        if (caretSlice < 0) {
            return;
        }
        // the rows measured whole decide the table as before (the rows not measured yet are those of the layout before)
        if (!this._resumedTableBuildHolds(build)) {
            return;
        }
        const oldSlice = previous.pages.flatMap((page) => [...page.skeTables.values()])
            .find((slice) => getTableIdAndSliceIndex(slice.tableId).tableId === build.table.tableId);
        // copies of the slices laid out, the rows the layout before finished marked as such
        const holder = clonePageFlowForPublish({
            ...build.curPage,
            sections: [],
            skeDrawings: new Map(),
            skeColumnGroups: new Map(),
            skeTables: new Map(built.map((slice, index) => [String(index), slice])),
        });
        const slices = [...holder.skeTables.values()];
        slices.forEach((slice, index) => slice.rows.forEach((row, rowIndex) => {
            if (isFinishedTableRow(built[index].rows[rowIndex])) {
                markFinishedTableRow(row);
            }
        }));
        if (!finishResumedTableSlicesPreview(build, slices) || oldSlice == null || slices.some((slice) => slice.width !== oldSlice.width)) {
            return;
        }
        // the slices placed as the block of the table places them, on a copy of the layout
        const curPage = getLastPage(ctx.skeleton.pages);
        if (curPage == null) {
            return;
        }
        const checkpoint = this._captureIncrementalParagraphCheckpoint(ctx, curPage);
        const resumed = ctx.resumeTableSlices;
        let pages: IDocumentSkeletonPage[] = [];
        try {
            ctx.resumeTableSlices = { tableStart: build.tableNode.startIndex, slices };
            const result = dealWithSection(ctx, ctx.viewModel, sectionNode, curPage, config, null, {
                startParagraphIndex: state.paragraphIndex,
                maxParagraphs: 1,
            });
            pages = [...ctx.skeleton.pages.slice(checkpoint.pageIndex), ...result.pages.filter((page) => !ctx.skeleton.pages.includes(page))];
        } catch {
            pages = [];
        } finally {
            ctx.resumeTableSlices = resumed;
        }
        const dirty = ctx.isDirty;
        const caretIndex = checkpoint.pageIndex + caretSlice;
        const laid = pages.slice(0, caretSlice + 1);
        const before = ctx.skeleton.pages[checkpoint.pageIndex - 1];
        // the page of the last line before the copies, over pages of the table that hold no line
        const borderNeighbour = checkpoint.pageIndex > 0
            ? ctx.skeleton.pages[getParagraphBorderNeighbourIndex(ctx.skeleton.pages, checkpoint.pageIndex)]
            : null;
        this._restoreIncrementalParagraphCheckpoint(ctx, checkpoint);
        if (dirty || laid.length !== caretSlice + 1 || pages.length < caretSlice + 2 || before == null) {
            return;
        }
        // the pages as a publication finishes them: their offsets, and the borders of their paragraphs
        const copies = laid.map(clonePageFlowForPublish);
        updateBlockIndex(copies, before.ed, ctx.docsConfig.documentCompatibilityPolicy);
        updateInlineDrawingCoordsAndBorder(ctx, copies);
        updateParagraphBorders(ctx, [clonePageFlowForPublish(borderNeighbour ?? before), ...copies], copies);
        if (!copies[caretSlice].sections.some((section) => section.columns.some((column) => holds(column.lines))) &&
            ![...copies[caretSlice].skeTables.values()].some((table) => table.rows.some((row) => row.cells.some(cellHolds)))) {
            return;
        }
        const published: IDocumentSkeletonCached = {
            ...ctx.skeleton,
            pages: [
                ...ctx.skeleton.pages.slice(0, checkpoint.pageIndex),
                ...copies,
                ...previous.pages.slice(caretIndex + 1).map(clonePageLayoutPlaceholderForPublish),
            ],
        };
        setPageParent(copies, published);
        this._skeletonData = published;
        state.anchorPublished = true;
        state.tablePreviewPublished = { publishedPageCount: caretIndex + 1 };
        state.lastPublishedPageCount = Math.max(state.lastPublishedPageCount, caretIndex + 1);
        // the end of the layout publishes again the pages it lays out otherwise (they are other objects)
        state.publishedSignatures ??= new Map();
        copies.forEach((page, offset) => {
            state.publishedSignatures!.set(checkpoint.pageIndex + offset, { page, signature: getPageContentSignature(page) });
        });
    }

    /**
     * A build started from a row of a table with lists in its cells counts their items as the whole measure of the table
     * does, before the slices: its rows from that row measured whole first; then the levels that a row before it, laid
     * out again by the slices for its notes, took off the counters (rollbackListCache) keep the items before that row.
     */
    private _measureWholeRowsAhead(
        ctx: ILayoutContext,
        build: ISlicedTableSkeletonBuildState,
        truncations: Map<string, Map<number, IParagraphList[]>> | undefined
    ): void {
        build.wholeRowsAhead = build.rowIndex;
        build.afterWholeRows = () => {
            const levels = ctx.skeletonResourceReference.skeListLevel;
            for (const [listId, depths] of truncations ?? []) {
                const counters = levels?.get(listId);
                if (counters == null) {
                    continue;
                }
                const next = [...counters];
                for (const [depth, items] of depths) {
                    next[depth] = [...items];
                }
                levels!.set(listId, next);
            }
        };
    }

    /**
     * Whether a build started from a row (startTableSkeletonsBuildFromRow) gives the slices of the table as its layout
     * from the first row would: its first slice decided as the layout before decided it, the rows measured whole with a
     * page break where the layout before had one (the whole table's hasPageBreak), and, for a build of the first slice,
     * rows measured whole higher than a page (the table is laid out in slices, not whole).
     */
    private _resumedTableBuildHolds(build: ISlicedTableSkeletonBuildState): boolean {
        if (build.resumedMismatch) {
            return false;
        }
        const measures = this._activeLayout?.ctx.bodyBlockStates?.tableRowMeasures.get(build.tableNode.startIndex);
        const rows = build.tableNode.children.length;
        if (build.resumedPrecomputed?.precomputed) {
            if (measures == null) {
                return false;
            }
            let pageBreak = false;
            for (let row = 0; row < rows; row++) {
                const measure = measures.get(row);
                if (measure == null) {
                    return false;
                }
                pageBreak ||= measure.pageBreak;
            }
            if (pageBreak !== build.resumedPrecomputed.pageBreak) {
                return false;
            }
        }
        if (build.wholeHeightAbove != null) {
            let height = 0;
            for (let row = 0; row < rows; row++) {
                height += measures?.get(row)?.height ?? 0;
            }
            return height > build.wholeHeightAbove;
        }
        return true;
    }

    /**
     * Whether a paragraph from `start` on in the body, or any paragraph of a story or a note, is an item that counts
     * in one of `lists` (the counters of the layout, keyed as linebreaking keys them: the first of the counter ids
     * a list shares, or its own id).
     */
    private _hasListItemsFrom(start: number, lists: ReadonlySet<string>): boolean {
        const snapshot = this.getViewModel().getSnapshot();
        const counted = (bullet: IParagraph['bullet']) => {
            if (bullet == null) {
                return false;
            }
            const listId = bullet.listId ?? '';
            const ids = bullet.listType == null ? undefined : snapshot.lists?.[bullet.listType]?.counterIds;
            return lists.has(ids?.includes(listId) ? ids[0] : listId);
        };
        const paragraphs = snapshot.body?.paragraphs ?? [];
        let low = 0;
        let high = paragraphs.length;
        while (low < high) {
            const middle = (low + high) >> 1;
            if (paragraphs[middle].startIndex < start) {
                low = middle + 1;
            } else {
                high = middle;
            }
        }
        for (let index = low; index < paragraphs.length; index++) {
            if (counted(paragraphs[index].bullet)) {
                return true;
            }
        }
        const stories = [
            ...Object.values(snapshot.headers ?? {}),
            ...Object.values(snapshot.footers ?? {}),
            ...Object.values(snapshot.notes ?? {}),
        ] as Array<{ body?: { paragraphs?: IParagraph[] } }>;
        return stories.some((story) => story?.body?.paragraphs?.some((paragraph) => counted(paragraph.bullet)) === true);
    }

    /**
     * The states the layout before wrote down for the blocks before `end` (and for the rows of the table at
     * `tableStart`, a start between two of its rows): those blocks keep them in the layout of an edit.
     */
    private _copyBodyBlockStates(previous: IDocumentSkeletonCached, ctx: ILayoutContext, end: number, tableStart?: number): void {
        const previousStates = getBodyBlockStates(previous);
        if (previousStates == null || ctx.bodyBlockStates == null) {
            return;
        }
        for (const [offset, state] of previousStates.blocks) {
            if (offset < end) {
                ctx.bodyBlockStates.blocks.set(offset, state);
            }
        }
        for (const [offset, rows] of previousStates.tableRows) {
            if (offset < end || offset === tableStart) {
                ctx.bodyBlockStates.tableRows.set(offset, new Map(rows));
            }
        }
        for (const [offset, rows] of previousStates.tableRowMeasures) {
            if (offset < end || offset === tableStart) {
                ctx.bodyBlockStates.tableRowMeasures.set(offset, new Map(rows));
            }
        }
        for (const [offset, rows] of previousStates.tableListRollbacks) {
            if (offset < end || offset === tableStart) {
                ctx.bodyBlockStates.tableListRollbacks.set(offset, new Set(rows));
            }
        }
        for (const [offset, rows] of previousStates.tableRowLists) {
            if (offset < end || offset === tableStart) {
                ctx.bodyBlockStates.tableRowLists.set(offset, new Map(rows));
            }
        }
        ctx.bodyBlockStates.references = previousStates.references;
        // the clears of the anchors of the drawings go on from those of the layout before, as its states count them
        setDrawingAnchorClearCount(ctx.skeleton.drawingAnchor, Math.max(
            getDrawingAnchorClearCount(ctx.skeleton.drawingAnchor),
            getDrawingAnchorClearCount(previous.drawingAnchor)
        ));
    }

    /**
     * The layout Worker keeps one layout of the document while it lays an edit out, not two: the pages of the layout
     * before that the new layout has gone past (`passed`, on the end of each page in the offsets of the edited
     * document) take the place of placeholders with their size and offsets, which the publications and the estimates
     * read; the pages ahead stay, for the meeting with the layout before and for the publications until they are laid
     * out. A layout that published copies (isolated publications) shows the pages of the layout before on the page:
     * it keeps them.
     */
    private _releasePassedPreviousPages(state: IIncrementalLayoutState, passed: (offset: number) => boolean): void {
        const previous = state.fieldPassBase ?? state.publicationBaseSkeleton;
        const clean = state.cleanStart;
        // nothing publishes the pages of the pass before of a layout laid out again for its fields
        if (
            previous == null || clean == null ||
            (state.fieldPassBase == null && (this._isolateIncrementalPublications || (state.priorityAnchor != null && !state.anchorPublished)))
        ) {
            return;
        }
        let index = Math.max(clean.releasedThrough ?? clean.pageIndex, clean.pageIndex);
        let releasedEnd = -1;
        for (; index < previous.pages.length; index++) {
            const page = previous.pages[index];
            if (!passed(page.ed)) {
                break;
            }
            if (!isReleasedPage(page)) {
                previous.pages[index] = releasePage(page);
            }
            releasedEnd = page.ed;
        }
        clean.releasedThrough = index;
        if (releasedEnd >= 0) {
            // the anchors of the drawings hold the lines of their paragraphs
            const anchors = previous.drawingAnchor?.get('');
            const keptEnd = state.ctx.skeleton.pages[clean.pageIndex - 1]?.ed ?? -1;
            for (const paragraphIndex of [...anchors?.keys() ?? []]) {
                if (paragraphIndex <= releasedEnd && paragraphIndex > keptEnd) {
                    anchors!.delete(paragraphIndex);
                }
            }
            // the skeleton has no complete layout any more until this one ends
            if (this._lastCompleteSkeletonData === previous) {
                this._lastCompleteSkeletonData = null;
            }
        }
    }

    /**
     * A layout of the whole document again (for its fields, or an edit laid out as a first layout) needs nothing of
     * the layouts before it but the size of their pages: the layout Worker lets them go, the layout before the edit and
     * the pass before this one, which the page has copied (isolated publications keep theirs: the page shows them).
     */
    private _releaseLayoutsBefore(state: IIncrementalLayoutState): void {
        // in place: whatever holds the list of the pages holds their placeholders now
        const release = (pages: IDocumentSkeletonPage[]) => {
            for (let index = 0; index < pages.length; index++) {
                if (!isReleasedPage(pages[index])) {
                    pages[index] = releasePage(pages[index]);
                }
            }
        };
        this._releaseFieldPassBase(state);
        if (this._isolateIncrementalPublications) {
            return;
        }
        const previous = state.publicationBaseSkeleton;
        if (previous != null) {
            release(previous.pages);
            previous.drawingAnchor?.clear();
            if (this._lastCompleteSkeletonData === previous) {
                this._lastCompleteSkeletonData = null;
            }
        }
        const shown = this._skeletonData;
        if (shown != null && shown !== state.ctx.skeleton) {
            release(shown.pages);
            // the anchors of the drawings of the pass before hold the lines of its paragraphs, and so its pages
            this._skeletonData = { ...shown, drawingAnchor: new Map() };
        }
        // the pages of the pass before are published again: their signatures are not needed
        state.publishedSignatures = undefined;
    }

    /**
     * What a pass laid out again for its fields can meet of the pass that ends: its pages after the last field of the
     * body that shows a page (PAGEREF, and PAGE and NUMPAGES in a Word document), which the next pass may show
     * otherwise. From there the next pass lays the body out as the one that ends did, when a page starts as it
     * started there and takes the same frame (_tryConvergeAtCleanStart). Null when the stories show what the body holds
     * (a resolver of their fields): the frames of the pages could then depend on it.
     */
    private _prepareFieldPassMeeting(
        state: IIncrementalLayoutState,
        retry: ILayoutContext
    ): { base: IDocumentSkeletonCached; invalidation: IDocumentLayoutInvalidation } | null {
        const { ctx } = state;
        if (
            state.mode !== 'paginated' ||
            ctx.headerFooterReferenceResolver != null ||
            retry.headerFooterReferenceResolver != null ||
            getBodyBlockStates(ctx.skeleton) == null ||
            ctx.skeleton.pages.length < 2
        ) {
            return null;
        }
        let end = 0;
        for (const range of ctx.viewModel.getBody()?.customRanges ?? []) {
            if (range.rangeType === CustomRangeType.FIELD && getBodyPageFieldKey(range) != null) {
                end = Math.max(end, range.endIndex + 1);
            }
        }
        return { base: ctx.skeleton, invalidation: { oldStart: end, oldEnd: end, newEnd: end } };
    }

    /** The pass before a pass laid out again for its fields, which nothing publishes: let go, in place. */
    private _releaseFieldPassBase(state: IIncrementalLayoutState): void {
        const base = state.fieldPassBase;
        if (base == null) {
            return;
        }
        for (let index = 0; index < base.pages.length; index++) {
            if (!isReleasedPage(base.pages[index])) {
                base.pages[index] = releasePage(base.pages[index]);
            }
        }
        base.drawingAnchor?.clear();
        state.fieldPassBase = undefined;
        state.fieldPassInvalidation = undefined;
    }

    /** Lays the document out again from its start, as a first layout (an edit whose clean start does not hold). */
    private _restartWholeLayout(state: IIncrementalLayoutState): void {
        this._releaseLayoutsBefore(state);
        const ctx = this._prepareLayoutContext();
        this._carryStoryFields(ctx);
        recordStoryPageCreations(ctx);
        state.fieldRestartShownPageCount = Math.max(state.fieldRestartShownPageCount, state.lastPublishedPageCount);
        state.paginationRevision++;
        state.ctx = ctx;
        state.fieldContext = undefined;
        state.cleanStart = undefined;
        // as a first layout: no anchor to publish before the others, nothing of the layout before to meet
        state.priorityAnchor = null;
        state.priorityPageIndex = -1;
        state.priorityPageEnd = null;
        state.invalidation = null;
        state.sectionIndex = 0;
        state.paragraphIndex = 0;
        state.sectionInitialized = false;
        state.sectionBreakConfig = null;
        state.layoutAnchor = null;
        state.laidOutThrough = -1;
        state.stableLaidOutThrough = -1;
        state.processedBlockCount = 0;
        state.pendingTableBuild = null;
        state.pendingSlicedTableBuild = null;
        state.pendingParagraphCheckpoint = null;
        state.stablePageCount = 0;
        state.finalizedPageCount = 0;
        state.lastPublishedPageCount = 0;
        state.lastPublishedBlockCount = 0;
        state.anchorPublished = false;
        state.reuseUnaffectedTail = false;
        state.reusedTail = false;
        state.tailConvergencePageCount = 0;
        state.interactionPageTail = null;
        state.interactionPageComplete = false;
        state.interactionWindowComplete = false;
        state.interactionWindowResume = null;
        state.complete = false;
    }

    private _restartDirtyIncrementalLayout(state: IIncrementalLayoutState): void {
        const { ctx } = state;
        const layoutAnchor = ctx.layoutStartPointer[''];

        // Match the established full-layout retry bound, but keep every retry on the
        // incremental scheduler. A wrapped floating object can invalidate lines that
        // precede its anchor; completing that retry synchronously would reintroduce the
        // exact long main-thread task that incremental pagination is meant to remove.
        if (layoutAnchor == null || (state.dirtyRetries.get(layoutAnchor) ?? 0) >= 10) {
            resetContext(ctx);
            this._finishIncrementalLayout(state);
            return;
        }

        const cleanStartBlock = state.cleanStart == null
            ? null
            : ctx.viewModel.getChildren()[state.cleanStart.section]?.children[state.cleanStart.block];
        if (cleanStartBlock != null && layoutAnchor < cleanStartBlock.startIndex) {
            // The layout goes back before the clean start of an edit: the document is laid out from its start.
            this._restartWholeLayout(state);
            return;
        }
        state.dirtyRetries.set(layoutAnchor, (state.dirtyRetries.get(layoutAnchor) ?? 0) + 1);
        resetContext(ctx);
        ctx.layoutStartPointer[''] = null;

        const sections = ctx.viewModel.getChildren();
        let sectionIndex = sections.findIndex(({ startIndex, endIndex }) =>
            layoutAnchor >= startIndex && layoutAnchor <= endIndex
        );
        if (sectionIndex < 0) {
            sectionIndex = 0;
        }
        const section = sections[sectionIndex];
        const paragraphIndex = Math.max(
            0,
            section?.children.findIndex(({ endIndex }) => endIndex === layoutAnchor) ?? 0
        );
        const processedBeforeSection = sections
            .slice(0, sectionIndex)
            .reduce((count, item) => count + item.children.length, 0);

        // A float can invalidate a paragraph on an earlier page, outside the
        // single block passed to dealWithSection in this scheduler slice.
        rollbackSectionPages(layoutAnchor, ctx.skeleton.pages, section?.children[paragraphIndex]?.startIndex);
        state.sectionIndex = sectionIndex;
        state.paragraphIndex = paragraphIndex;
        state.sectionInitialized = false;
        state.sectionBreakConfig = null;
        state.layoutAnchor = layoutAnchor;
        state.laidOutThrough = layoutAnchor - 1;
        state.stableLaidOutThrough = -1;
        state.processedBlockCount = processedBeforeSection + paragraphIndex;
        state.pendingTableBuild = null;
        state.pendingSlicedTableBuild = null;
        state.pendingParagraphCheckpoint = null;
        state.complete = false;
        state.reusedTail = false;
        state.tailConvergencePageCount = ctx.skeleton.pages.length;
        state.interactionPageTail = null;
        state.interactionPageComplete = false;
        state.interactionWindowComplete = false;
        state.interactionWindowResume = null;

        const dirtyPageIndex = this._findBodyPageIndex(ctx.skeleton.pages, layoutAnchor);
        const stablePrefixCount = Math.max(0, dirtyPageIndex);
        state.stablePageCount = Math.min(state.stablePageCount, stablePrefixCount);
        state.finalizedPageCount = Math.min(state.finalizedPageCount, stablePrefixCount);
        state.lastPublishedPageCount = Math.min(state.lastPublishedPageCount, stablePrefixCount);
        state.lastPublishedBlockCount = Math.min(state.lastPublishedBlockCount, state.processedBlockCount);
        if (state.priorityPageIndex >= stablePrefixCount) {
            state.anchorPublished = false;
        }
        if (state.fromMap != null || state.cleanStart != null) {
            // The pages before the start of a layout from a map or of an edit are not laid out: they stay as they are.
            const start = state.fromMap?.startPageIndex ?? state.cleanStart!.pageIndex;
            state.stablePageCount = Math.max(state.stablePageCount, start);
            state.finalizedPageCount = Math.max(state.finalizedPageCount, start);
            state.lastPublishedPageCount = Math.max(state.lastPublishedPageCount, start);
        }
    }

    private _finishIncrementalLayout(state: IIncrementalLayoutState): void {
        const { ctx } = state;
        const { skeleton } = ctx;
        if (state.fromMap != null) {
            this._finishMapLayout(state);
            return;
        }
        if (state.mode === 'continuous') {
            const fragmentGeometry = skeleton.pages.map(clonePageFlowForPublish);
            updateBlockIndex(fragmentGeometry, -1, ctx.docsConfig.documentCompatibilityPolicy);
            fragmentGeometry.forEach((geometry, index) => {
                const page = skeleton.pages[index];
                if (page != null) {
                    page.height = geometry.height;
                    page.width = geometry.width;
                }
            });
        }
        removeDupPages(ctx);
        mergeContinuousDuplicatePages(skeleton.pages, state.mode === 'continuous');
        if (ctx.footnoteLayout) {
            const sections = ctx.viewModel.getChildren();
            const config = ctx.sectionBreakConfigCache.get(sections[sections.length - 1]?.endIndex ?? -1)
                ?? prepareSectionBreakConfig(ctx, sections.length - 1);
            ctx.footnoteLayout.finish(skeleton.pages, config);
            updateBlockIndex(skeleton.pages, -1, ctx.docsConfig.documentCompatibilityPolicy);
        }
        if (state.mode === 'continuous') {
            updateBlockIndex(skeleton.pages, -1, ctx.docsConfig.documentCompatibilityPolicy);
            updateInlineDrawingCoordsAndBorder(ctx, skeleton.pages);
            layoutPagelessDocumentNotes(ctx, prepareSectionBreakConfig(ctx, ctx.viewModel.getChildren().length - 1));
        }
        for (const hSkeMap of skeleton.skeHeaders.values()) {
            for (const page of hSkeMap.values()) {
                updateInlineDrawingCoordsAndBorder(ctx, [page]);
            }
        }
        for (const fSkeMap of skeleton.skeFooters.values()) {
            for (const page of fSkeMap.values()) {
                updateInlineDrawingCoordsAndBorder(ctx, [page]);
            }
        }
        if (state.mode === 'paginated') {
            // As at the end of a pass of calculate(): every page has its offsets and inline drawings before the fields
            // are measured, and with the context that laid the body out.
            this._finalizePaginatedPagesForPublication(state, skeleton.pages.length);
            // calculate() places the inline drawings once, with the anchors its pass ends with (a layout of a cell
            // may have cleared them since, resetContext): the pages placed them as they were finalized.
            updateInlineDrawingCoords(ctx, skeleton.pages);
        }
        // The fields of the stories and of the body, as calculate() settles them: when the stories keep their room
        // and drawings on every page, the body of this pass stays and only the stories are laid out again.
        // Every page has the offsets of the document once finalized: the fields are measured on the pages themselves.
        const pagesFinalized = state.mode === 'paginated' && state.finalizedPageCount >= skeleton.pages.length;
        let fields = ctx;
        let retry = this._prepareFieldCountRetry(fields, pagesFinalized);
        while (retry != null) {
            const stories = layoutStoriesForFieldRetry(fields, retry);
            if (stories !== StoryRelayout.REUSED) {
                if (stories === StoryRelayout.CHANGED) {
                    retry = this._prepareFieldCountRetry(fields, pagesFinalized)!;
                }
                break;
            }
            fields = retry;
            state.fieldContext = retry;
            retry = this._prepareFieldCountRetry(fields, pagesFinalized);
        }
        if (fields !== ctx) {
            // The body stays: the pages it laid out keep their objects and get the new stories. The context that laid
            // the body out stays the active one (its caches finalize the pages still to publish); the pages already
            // published show other stories now, and a consumer that copied them (the layout Worker) takes them again.
            state.paginationRevision++;
            ctx.fieldReferencePages = fields.fieldReferencePages;
        }
        if (retry != null) {
            // The pass that ends is the pass before of the next one: the next one meets it after the fields of the body
            // that may show other pages (_prepareFieldPassMeeting).
            const meeting = this._prepareFieldPassMeeting(state, retry);
            this._releaseLayoutsBefore(state);
            state.fieldPassBase = meeting?.base;
            state.fieldPassInvalidation = meeting?.invalidation;
            recordStoryPageCreations(retry);
            state.fieldRestartShownPageCount = Math.max(state.fieldRestartShownPageCount, state.lastPublishedPageCount);
            state.paginationRevision++;
            state.ctx = retry;
            // the context whose fields the pass kept is that of the pass before
            state.fieldContext = undefined;
            // the pass lays the whole document out: it can meet the pass before only
            state.cleanStart = meeting == null ? undefined : { pageIndex: 0, section: 0, block: 0, pendingRowBuild: null };
            state.sectionIndex = 0;
            state.paragraphIndex = 0;
            state.sectionInitialized = false;
            state.sectionBreakConfig = null;
            state.layoutAnchor = null;
            state.laidOutThrough = -1;
            state.stableLaidOutThrough = -1;
            state.processedBlockCount = 0;
            state.pendingTableBuild = null;
            state.pendingSlicedTableBuild = null;
            state.pendingParagraphCheckpoint = null;
            state.stablePageCount = 0;
            state.finalizedPageCount = 0;
            state.lastPublishedPageCount = 0;
            state.lastPublishedBlockCount = 0;
            state.anchorPublished = false;
            state.reuseUnaffectedTail = false;
            state.reusedTail = false;
            state.tailConvergencePageCount = 0;
            state.interactionPageTail = null;
            state.interactionPageComplete = false;
            state.interactionWindowComplete = false;
            state.interactionWindowResume = null;
            return;
        }
        // Reference projection resolves fields against the finalized page offsets.
        if (state.mode === 'paginated' && hasDocumentReferenceLayout(ctx.viewModel.getDataModel())) {
            this._finalizePaginatedPagesForPublication(state, skeleton.pages.length);
        }
        ctx.skeleton = this._projectReferenceLayout(skeleton);
        setPageParent(ctx.skeleton.pages, ctx.skeleton);
        state.complete = true;
        state.stableLaidOutThrough = state.laidOutThrough;
    }

    /**
     * The layout map of the last complete layout (layout-map.ts): plain JSON, with the pages, their geometry, the
     * clean starts and what the pages depend on across the document. Null for a document laid out without pages.
     */
    /**
     * Whether pages published before the end of the last layout still wait to be compared with what they show now
     * (checkRevisedPages).
     */
    hasPendingRevisionChecks(): boolean {
        return this._pendingRevisionChecks != null;
    }

    /**
     * Compares, within `budgetMs`, the pages a shared publication published before the end of the layout with what
     * they show now: the indexes of those that changed, and whether every page has been compared.
     */
    checkRevisedPages(budgetMs: number): { done: boolean; revised: number[] } {
        const checks = this._pendingRevisionChecks;
        if (checks == null) {
            return { done: true, revised: [] };
        }
        const started = performance.now();
        const revised: number[] = [];
        while (checks.entries.length > 0) {
            const [index, published] = checks.entries.pop()!;
            const page = checks.pages[index];
            if (page != null && (page !== published.page || getPageContentSignature(page) !== published.signature)) {
                revised.push(index);
            }
            if (performance.now() - started >= budgetMs) {
                break;
            }
        }
        if (checks.entries.length === 0) {
            this._pendingRevisionChecks = null;
        }
        return { done: this._pendingRevisionChecks == null, revised: revised.sort((left, right) => left - right) };
    }

    private _pendingRevisionChecks: {
        pages: IDocumentSkeletonPage[];
        entries: Array<[number, { page: IDocumentSkeletonPage; signature: string }]>;
    } | null = null;

    getLayoutMap(): IDocumentLayoutMap | null {
        // The map of the document as it is: none while the layout of an edit goes on, or when the document changed
        // after its last complete layout.
        const model = this.getViewModel().getDataModel();
        if (
            (this._activeLayout != null && !this._activeLayout.complete && !this._activeLayout.cancelled) ||
            this._completedDataModel?.model !== model ||
            this._completedDataModel.revision !== model.getMutationRevision()
        ) {
            return null;
        }
        return this._layoutMapUpTo();
    }

    private _completedDataModel: { model: DocumentDataModel; revision: number } | null = null;

    private _recordCompletedDataModel(): void {
        const model = this.getViewModel().getDataModel();
        this._completedDataModel = { model, revision: model.getMutationRevision() };
    }

    /**
     * The layout map of the last complete layout, or of its pages up to `limit` only, with the counters of the lists
     * written for its last clean start only (the start an edit lays out again from).
     */
    /**
     * Whether a complete layout can have clean starts (layout-map.ts): it wrote down its states, its fields have no cycle
     * and no resolver of the host, the stories have no lists, the document has no endnotes and no references laid out by
     * the host, and no page is a placeholder.
     */
    private _allowsCleanStarts(data: IDocumentSkeletonCached): boolean {
        const fields = this._completedFieldState;
        const viewModel = this.getViewModel();
        const model = viewModel.getDataModel();
        if (fields == null || getBodyBlockStates(data) == null) {
            return false;
        }
        const snapshot = viewModel.getSnapshot();
        const { headerTreeMap, footerTreeMap } = viewModel.getHeaderFooterTreeMap();
        const storiesHaveLists = [...headerTreeMap.values(), ...footerTreeMap.values()]
            .some((story) => story.getBody()?.paragraphs?.some((paragraph) => paragraph.bullet != null));
        const hasEndnotes = Object.values(snapshot.notes ?? {}).some((note) => note?.type === 'endnote');
        return !fields.cycle && !fields.resolver && !storiesHaveLists && !hasEndnotes &&
            !hasDocumentReferenceLayout(model) && data.pages.every((page) => !page.isLayoutPlaceholder);
    }

    private _layoutMapUpTo(limit?: number): IDocumentLayoutMap | null {
        const data = this._lastCompleteSkeletonData;
        const fields = this._completedFieldState;
        const viewModel = this.getViewModel();
        const model = viewModel.getDataModel();
        if (data == null || fields == null || model.documentStyle.documentFlavor !== DocumentFlavor.TRADITIONAL || data.pages.length === 0) {
            return null;
        }
        const states = getBodyBlockStates(data);
        const allowStarts = this._allowsCleanStarts(data);
        const blocks = this._getTopLevelBlocks(viewModel.getChildren());
        const blockByFlowStart = new Map(blocks.map((entry, index) => [getBlockFlowStart(entry.block), { ...entry, index }]));
        const geometries: DocumentLayoutMapGeometry[] = [];
        const geometryIndexes = new Map<string, number>();
        const lists: DocumentLayoutMapLists[] = [];
        const listIndexes = new Map<string, number>();
        // The section that first laid out each header and footer: a story shared by width is laid out once, with the
        // section of the first page that shows it, and a layout from a later section would lay it out with its own.
        const storySections = new Map<string, string | undefined>();
        const storiesLaidBy = (page: IDocumentSkeletonPage) => [
            JSON.stringify(['header', page.headerId, page.headerLayoutKey ?? page.pageWidth]),
            JSON.stringify(['footer', page.footerId, page.footerLayoutKey ?? page.pageWidth]),
        ];
        // A page that goes on with a table of the body of the page before, at a row that page does not reach: the
        // layout starts from that row, with the state the table had when it first measured it (ITableRowStart).
        const bodyParagraphs = viewModel.getBody()?.paragraphs ?? [];
        const tablesBySource = new Map((viewModel.getBody()?.tables ?? []).map((table) => [table.tableId, table]));
        const findTableRowStart = (page: IDocumentSkeletonPage, previous: IDocumentSkeletonPage) => {
            const sliceOf = (target: IDocumentSkeletonPage) => [...target.skeTables.values()].find((slice) =>
                slice.tableSource?.textWrap === TableTextWrapType.NONE && slice.rows.some((row) => !row.isRepeatRow));
            const slice = sliceOf(page);
            const before = sliceOf(previous);
            const tableId = slice?.tableId.split('#-#')[0];
            if (slice == null || before == null || before.tableId.split('#-#')[0] !== tableId || slice.top > 0.001) {
                return null;
            }
            const row = slice.rows.find((item) => !item.isRepeatRow)!;
            const range = tablesBySource.get(tableId!);
            if (range == null || before.rows.some((item) => !item.isRepeatRow && item.index === row.index) ||
                // the notes of the page before, which the row's first measure sees there, are not written down
                (previous.notes?.length ?? 0) > 0 || (previous.noteDecorations?.length ?? 0) > 0 ||
                page.sections.some((section) => section.columns.some((column) => column.lines.some((line) => line.top < slice.top + slice.height - 0.001 && line.st < range.startIndex)))) {
                return null;
            }
            const source = slice.tableSource;
            // Merged rows and lists in the cells carry state across rows that the start does not write down.
            if (source.tableRows.some((item) => item.tableCells.some((cell) => (cell.rowSpan ?? 1) > 1)) ||
                bodyParagraphs.some((paragraph) => paragraph.startIndex > range.startIndex && paragraph.startIndex < range.endIndex && paragraph.bullet != null)) {
                return null;
            }
            const recorded = states?.tableRows.get(range.startIndex)?.get(row.index);
            if (recorded == null || recorded.opening > 0 || recorded.keptWithParagraph) {
                return null;
            }
            const tablePage = data.pages.findIndex((candidate) => [...candidate.skeTables.values()].some((item) => item.tableId.split('#-#')[0] === tableId));
            const { opening: _opening, keptWithParagraph: _kept, ...start } = recorded;
            return { tableStart: range.startIndex, start: { ...start, tablePage } };
        };
        const pendingLists: Array<[IDocumentLayoutMapStart, Map<string, IParagraphList[][]>]> = [];
        const pages = (limit == null ? data.pages : data.pages.slice(0, limit + 1)).map((page, index): IDocumentLayoutMapPage => {
            const storiesKeepSection = storiesLaidBy(page).every((key) => !storySections.has(key) || storySections.get(key) === page.sectionId);
            for (const key of storiesLaidBy(page)) {
                if (!storySections.has(key)) {
                    storySections.set(key, page.sectionId);
                }
            }
            const geometry = getPageGeometry(page);
            const geometryKey = JSON.stringify(geometry);
            let geometryIndex = geometryIndexes.get(geometryKey);
            if (geometryIndex == null) {
                geometryIndex = geometries.push(geometry) - 1;
                geometryIndexes.set(geometryKey, geometryIndex);
            }
            const entry: IDocumentLayoutMapPage = { st: page.st, ed: page.ed, number: page.pageNumber, geometry: geometryIndex };
            if (page.pageNumberFormat != null) {
                entry.format = String(page.pageNumberFormat);
            }
            if (page.sectionId != null) {
                entry.sectionId = page.sectionId;
            }
            // The first page starts with the first block of the document, whatever it holds.
            const previous = data.pages[index - 1];
            const tableRow = allowStarts && index > 0 ? findTableRowStart(page, previous) : null;
            const block = index === 0
                ? (blocks[0] && { ...blocks[0], index: 0 })
                : tableRow != null ? blockByFlowStart.get(tableRow.tableStart) : blockByFlowStart.get(page.st);
            const state = block == null ? undefined : states?.blocks.get(block.block.startIndex);
            // The first page starts the document: only the state of its first block is needed.
            const clean = allowStarts && block != null && state != null && (index === 0 || (
                (tableRow != null || previous.ed < page.st) &&
                storiesKeepSection &&
                // A section's first paragraph collapses its space before with the space after of the section before.
                !(block.paragraphIndex === 0 && block.sectionIndex > 0 && (getLastLine(previous)?.spaceBelowApply ?? 0) > 0) &&
                !hasMovedLines(page) &&
                !hasMovedLines(previous) &&
                page.sections.length === 1 &&
                !(page.notes ?? []).some((note) => note.continued) &&
                !(page.noteDecorations ?? []).some((decoration) => decoration.kind !== 'separator') &&
                page.sections[0].columns[0]?.lines[0]?.paragraphBorders == null));
            if (clean) {
                entry.start = {
                    section: block.sectionIndex,
                    block: block.paragraphIndex,
                    pageNumberStart: page.pageNumberStart ?? 1,
                    breakType: page.breakType,
                    lists: -1,
                };
                pendingLists.push([entry.start, state.lists]);
                if (page.isExplicitPageBreak != null) {
                    entry.start.explicitPageBreak = page.isExplicitPageBreak;
                }
                if (tableRow != null) {
                    entry.start.tableRow = tableRow.start;
                }
                if (page.isNaturalPageOverflow != null) {
                    entry.start.naturalPageOverflow = page.isNaturalPageOverflow;
                }
            }
            return entry;
        });
        // The counters of the lists of every clean start, or of the last one when the map stops at a page.
        for (const [start, state] of limit == null ? pendingLists : pendingLists.slice(-1)) {
            const serialized = serializeListState(state);
            const listKey = JSON.stringify(serialized);
            let listIndex = listIndexes.get(listKey);
            if (listIndex == null) {
                listIndex = lists.push(serialized) - 1;
                listIndexes.set(listKey, listIndex);
            }
            start.lists = listIndex;
        }
        return {
            version: DOCUMENT_LAYOUT_MAP_VERSION,
            pageCount: pages.length,
            geometries,
            pages,
            fields: {
                ...(fields.pageCount == null ? {} : { pageCount: fields.pageCount }),
                storyPageNumbers: [...(fields.storyPageNumbers ?? [])].map(([key, numbers]) => [key, numbers.map((number) => ({ ...number }))]),
                ...(fields.references == null ? {} : { references: [...fields.references].map(([key, reference]) => [key, { ...reference }] as [string, IPageReference]) }),
                ...(states == null || states.references === fields.references
                    ? {}
                    : { bodyReferences: states.references == null ? null : [...states.references].map(([key, reference]) => [key, { ...reference }] as [string, IPageReference]) }),
            },
            lists,
        };
    }

    /**
     * Starts laying the document out from its layout map: from the clean start nearest before `pageIndex`, up to that
     * page, in slices of stepLayoutFromMap. The other pages are placeholders of the size the map gives. Returns the
     * generation, or null when the map cannot be used (another format, or no clean start before the page).
     */
    startLayoutFromMap(map: IDocumentLayoutMap, pageIndex: number): number | null {
        if (map?.version !== DOCUMENT_LAYOUT_MAP_VERSION || map.pages.length !== map.pageCount || map.pageCount === 0) {
            return null;
        }
        const target = Math.max(0, Math.min(map.pageCount - 1, Math.floor(pageIndex)));
        let startPageIndex = target;
        while (startPageIndex >= 0 && map.pages[startPageIndex].start == null) {
            startPageIndex--;
        }
        if (startPageIndex < 0) {
            return null;
        }
        // The same map: the pages laid out stay, and the layout that is going on goes on when the page is ahead of it
        // and no clean start lies between them.
        const session = this._mapLayout?.map === map ? this._mapLayout : null;
        if (session != null) {
            if (session.laid.has(target)) {
                session.readyGeneration = ++this._layoutGeneration;
                session.readyTarget = target;
                return session.readyGeneration;
            }
            const run = session.run;
            const runState = run?.fromMap;
            if (run != null && runState != null && runState.mismatch == null && !run.complete &&
                target > runState.targetPageIndex && startPageIndex <= runState.verifiedEnd) {
                runState.targetPageIndex = target;
                return run.generation;
            }
        }
        const entry = map.pages[startPageIndex];
        const start = entry.start!;
        const sections = this.getViewModel().getChildren();
        const sectionNode = sections[start.section];
        const blockNode = sectionNode?.children[start.block];
        const tableNode = blockNode?.children.length === 1 && blockNode.children[0].nodeType === DataStreamTreeNodeType.TABLE
            ? blockNode.children[0]
            : null;
        if (
            blockNode == null ||
            (start.tableRow == null && startPageIndex > 0 && getBlockFlowStart(blockNode) !== entry.st) ||
            (start.tableRow != null && (tableNode == null || start.tableRow.tablePage < 0 || start.tableRow.tablePage >= startPageIndex))
        ) {
            return null;
        }

        this.cancelIncrementalLayout();
        this._externalLayoutProgress = null;
        this._externalProtectedPages = null;
        this._externalProtectedContinuousLayout = null;
        const ctx = this._prepareLayoutContext();
        // The fields as the complete layout showed them.
        ctx.fieldPageCount = map.fields.pageCount;
        ctx.headerFooterFieldPageNumbers = new Map(map.fields.storyPageNumbers.map(([key, numbers]) => [key, numbers.map((number) => ({ ...number }))]));
        const references = map.fields.references == null ? undefined : new Map(map.fields.references.map(([key, reference]) => [key, { ...reference }]));
        // The body is laid out with the pages it was laid out with, and its fields then show the final ones in place.
        ctx.fieldReferencePages = map.fields.bodyReferences === undefined
            ? references
            : map.fields.bodyReferences == null ? undefined : new Map(map.fields.bodyReferences.map(([key, reference]) => [key, { ...reference }]));
        // The counters of the lists before the block.
        const paragraphs = new Map((ctx.viewModel.getBody()?.paragraphs ?? []).map((paragraph) => [paragraph.startIndex, paragraph]));
        for (const [listId, levels] of map.lists[start.lists] ?? []) {
            ctx.skeletonResourceReference.skeListLevel?.set(listId, levels.map((level) => level == null
                ? []
                : [{ paragraph: (paragraphs.get(level[0]) ?? { startIndex: level[0] }) as IParagraphList['paragraph'], bullet: JSON.parse(JSON.stringify(level[1])) }]));
        }
        for (let index = 0; index < startPageIndex; index++) {
            const placeholder = createMapPlaceholderPage(map.pages[index], map.geometries[map.pages[index].geometry]);
            placeholder.parent = ctx.skeleton;
            ctx.skeleton.pages.push(placeholder);
        }
        const sectionBreakConfig = prepareSectionBreakConfig(ctx, start.section);
        sectionBreakConfig.pageNumberStart = start.pageNumberStart;
        ctx.sectionBreakConfigCache.set(sectionNode.endIndex, sectionBreakConfig);
        const page = createSkeletonPage(ctx, sectionBreakConfig, ctx.skeletonResourceReference, entry.number, start.breakType);
        copyPageBoundaryMetadata(page, {
            breakType: start.breakType,
            isExplicitPageBreak: start.explicitPageBreak,
            isNaturalPageOverflow: start.naturalPageOverflow,
        } as IDocumentSkeletonPage);
        page.parent = ctx.skeleton;
        ctx.skeleton.pages.push(page);
        // A start between two rows of a table: its slices from that row are laid out first, then its block lays them
        // out from this page (ctx.resumeTableSlices).
        const pendingRowBuild = start.tableRow == null || tableNode == null
            ? null
            : startTableSkeletonsBuildFromRow(
                ctx,
                ctx.skeleton.pages[start.tableRow.tablePage],
                ctx.viewModel,
                tableNode,
                sectionBreakConfig,
                start.tableRow,
                createSkeletonPage(ctx, sectionBreakConfig, ctx.skeletonResourceReference, map.pages[startPageIndex - 1].number)
            );
        if (start.tableRow != null && pendingRowBuild == null) {
            return null;
        }
        if (pendingRowBuild != null && start.tableRow?.sliceIndex === 0) {
            // the table is laid out in slices when its rows measured whole pass the room of a page
            pendingRowBuild.wholeHeightAbove = page.pageHeight - page.marginTop - page.marginBottom;
        }

        const generation = ++this._layoutGeneration;
        const topLevelBlocks = this._getTopLevelBlocks(sections);
        const processedBlockCount = topLevelBlocks.findIndex((block) => block.block === blockNode);
        const mapLayout = session ?? {
            map,
            laid: new Map<number, IDocumentSkeletonPage>(),
            skeHeaders: new Map(),
            skeFooters: new Map(),
            run: null,
            readyGeneration: null,
            readyTarget: -1,
        };
        mapLayout.readyGeneration = null;
        this._mapLayout = mapLayout;
        mapLayout.run = {
            generation,
            reason: 'initial',
            mode: 'paginated',
            publicationBaseSkeleton: null,
            ctx,
            sectionIndex: start.section,
            paragraphIndex: start.block,
            sectionInitialized: true,
            sectionBreakConfig,
            layoutAnchor: null,
            priorityAnchor: null,
            minimumPublicationHeight: 0,
            priorityPageIndex: -1,
            priorityPageEnd: null,
            interactionPageTail: null,
            interactionPageComplete: false,
            interactionWindowComplete: false,
            interactionWindowResume: null,
            invalidation: null,
            laidOutThrough: entry.st - 1,
            stableLaidOutThrough: -1,
            complete: false,
            cancelled: false,
            processedBlockCount,
            totalBlockCount: topLevelBlocks.length,
            startedAt: getLayoutNow(),
            maxBlockDuration: 0,
            pendingTableBuild: null,
            pendingSlicedTableBuild: null,
            pendingParagraphCheckpoint: null,
            stablePageCount: startPageIndex,
            finalizedPageCount: startPageIndex,
            anchorPublished: true,
            lastPublishedPageCount: startPageIndex,
            lastPublishedBlockCount: processedBlockCount,
            publicationRevision: 0,
            reuseUnaffectedTail: false,
            paginationRevision: 0,
            fieldRestartShownPageCount: 0,
            allowMetadataOnlyStructuralTailReuse: false,
            reusedTail: false,
            tailConvergencePageCount: ctx.skeleton.pages.length,
            dirtyRetries: new Map(),
            preparedHyphenationNodes: new WeakSet(),
            publishedPageCopies: new WeakMap(),
            pendingHyphenation: null,
            hyphenationError: null,
            waitForHyphenationPatterns: false,
            fromMap: {
                map,
                startPageIndex,
                targetPageIndex: target,
                section: start.section,
                block: start.block,
                mismatch: null,
                publishedPlaceholders: session != null,
                pendingRowBuild: pendingRowBuild ?? null,
                verifiedEnd: startPageIndex,
            },
        };
        return generation;
    }

    /**
     * Lays out, for at most `budgetMs`, the pages a layout started from a map must reach, and publishes them with
     * placeholders of the map for every other page: the first slice publishes every page of the map. Each page laid
     * out is checked against the map; a mismatch ends the layout, and the caller drops the map.
     */
    stepLayoutFromMap(generation: number, budgetMs = 8): IDocumentLayoutMapProgress {
        const session = this._mapLayout;
        const sliceStartedAt = getLayoutNow();
        if (session != null && session.readyGeneration === generation) {
            // Every page asked for is laid out already.
            session.readyGeneration = null;
            this._publishMapLayout();
            return { generation, done: true, mismatch: null, firstPageIndex: -1, lastPageIndex: -1, pageCount: session.map.pageCount, didPublish: true, elapsedTime: 0 };
        }
        const state = session?.run;
        const mapState = state?.fromMap;
        if (session == null || state == null || mapState == null || state.generation !== generation) {
            return { generation, done: true, mismatch: 'cancelled', firstPageIndex: -1, lastPageIndex: -1, pageCount: 0, didPublish: false, elapsedTime: 0 };
        }
        const { map } = mapState;
        const { ctx } = state;
        // The page after the target has begun: the target is complete.
        const reached = () => state.complete || ctx.skeleton.pages.length > mapState.targetPageIndex + 1;
        let didPublish = false;
        if (!mapState.publishedPlaceholders) {
            mapState.publishedPlaceholders = true;
            this._publishMapLayout();
            didPublish = true;
        }
        while (!reached() && mapState.mismatch == null) {
            const blockStartedAt = getLayoutNow();
            if (mapState.pendingRowBuild != null) {
                const build = mapState.pendingRowBuild;
                if (stepTableSkeletonsBuild(build)) {
                    mapState.pendingRowBuild = null;
                    if (!build.result?.skeTables.length) {
                        mapState.mismatch = 'the table does not go on from the row of the map';
                    } else {
                        ctx.resumeTableSlices = { tableStart: build.tableNode.startIndex, slices: build.result.skeTables };
                    }
                }
                if (getLayoutNow() - sliceStartedAt >= budgetMs) {
                    break;
                }
                continue;
            }
            this._advanceIncrementalLayout(state);
            state.maxBlockDuration = Math.max(state.maxBlockDuration, getLayoutNow() - blockStartedAt);
            if (
                state.sectionIndex < mapState.section ||
                (state.sectionIndex === mapState.section && state.paragraphIndex < mapState.block && !state.complete) ||
                ctx.skeleton.pages.length <= mapState.startPageIndex
            ) {
                mapState.mismatch = 'the layout went back before the start of the map';
            }
            if (state.pendingHyphenation != null || getLayoutNow() - sliceStartedAt >= budgetMs) {
                break;
            }
        }
        let firstPageIndex = -1;
        let lastPageIndex = -1;
        if (mapState.mismatch == null && reached()) {
            const end = state.complete ? ctx.skeleton.pages.length : mapState.targetPageIndex + 1;
            const from = mapState.verifiedEnd;
            this._finalizePaginatedPagesForPublication(state, end);
            if (map.fields.bodyReferences !== undefined && map.fields.references != null && end > from) {
                const laid = ctx.skeleton.pages.slice(from, end);
                const references = new Map(map.fields.references.map(([key, reference]) => [key, { ...reference }]));
                const within: [number, number] = [map.pages[from].st, map.pages[Math.min(end, map.pageCount) - 1].ed];
                if (!this._applyPageReferencesInPlace(ctx, references, laid, within)) {
                    mapState.mismatch = `the fields of pages ${from + 1}-${end} do not take the pages of the map in place`;
                }
            }
            for (let index = from; index < end && mapState.mismatch == null; index++) {
                const entry = map.pages[index];
                const page = ctx.skeleton.pages[index];
                if (entry == null || !matchesMapPage(page, entry, map.geometries[entry.geometry])) {
                    mapState.mismatch = `page ${index + 1} is ${JSON.stringify([page?.st, page?.ed, page?.pageNumber, page && getPageGeometry(page)])}, the map says ${JSON.stringify([entry?.st, entry?.ed, entry?.number, entry && map.geometries[entry.geometry]])}`;
                }
            }
            if (mapState.mismatch == null && state.complete && ctx.skeleton.pages.length !== map.pageCount) {
                mapState.mismatch = `the document has ${ctx.skeleton.pages.length} pages, the map ${map.pageCount}`;
            }
            if (mapState.mismatch == null && end > from) {
                for (let index = from; index < end; index++) {
                    session.laid.set(index, ctx.skeleton.pages[index]);
                }
                for (const [target, source] of [[session.skeHeaders, ctx.skeleton.skeHeaders], [session.skeFooters, ctx.skeleton.skeFooters]] as const) {
                    for (const [segmentId, pages] of source) {
                        target.set(segmentId, new Map([...(target.get(segmentId) ?? []), ...pages]));
                    }
                }
                mapState.verifiedEnd = end;
                firstPageIndex = from;
                lastPageIndex = end - 1;
                this._publishMapLayout();
                didPublish = true;
            }
        }
        const done = mapState.mismatch != null || reached();
        const progress: IDocumentLayoutMapProgress = {
            generation,
            done,
            mismatch: mapState.mismatch,
            firstPageIndex,
            lastPageIndex,
            pageCount: map.pageCount,
            didPublish,
            elapsedTime: getLayoutNow() - sliceStartedAt,
        };
        if (mapState.mismatch != null) {
            // The map does not hold: everything laid out from it is dropped.
            this._mapLayout = null;
        }
        return progress;
    }

    /**
     * The offsets of the body on the pages laid out so far, as calculate() gives them. A layout started from a map
     * holds placeholders before its start: the offsets go on from the end of the last one.
     */
    private _updateLaidOutBlockIndex(state: IIncrementalLayoutState, pages: IDocumentSkeletonPage[]): void {
        const policy = state.ctx.docsConfig.documentCompatibilityPolicy;
        const start = state.fromMap?.startPageIndex ?? state.cleanStart?.pageIndex;
        if (start == null) {
            updateBlockIndex(pages, -1, policy);
            return;
        }
        updateBlockIndex(pages.slice(start), pages[start - 1]?.ed ?? -1, policy);
    }

    /** Publishes the pages laid out from the map, and its placeholders for every other page. */
    private _publishMapLayout(): void {
        const session = this._mapLayout!;
        const { map } = session;
        const pages = map.pages.map((entry, index) => session.laid.get(index) ?? createMapPlaceholderPage(entry, map.geometries[entry.geometry]));
        const source = session.run?.ctx.skeleton;
        const published: IDocumentSkeletonCached = {
            ...(source ?? getNullSkeleton()),
            skeHeaders: session.skeHeaders,
            skeFooters: session.skeFooters,
            pages,
        };
        setPageParent(pages, published);
        this._skeletonData = published;
        this._dirty$.next(true);
    }

    /** The end of a layout started from a map, at the end of the document: what calculate() does after its pages. */
    private _finishMapLayout(state: IIncrementalLayoutState): void {
        const { ctx } = state;
        const { skeleton } = ctx;
        const { startPageIndex } = state.fromMap!;
        removeDupPages(ctx);
        if (ctx.footnoteLayout) {
            const sections = ctx.viewModel.getChildren();
            const config = ctx.sectionBreakConfigCache.get(sections[sections.length - 1]?.endIndex ?? -1)
                ?? prepareSectionBreakConfig(ctx, sections.length - 1);
            ctx.footnoteLayout.finish(skeleton.pages, config);
            updateBlockIndex(skeleton.pages.slice(startPageIndex), skeleton.pages[startPageIndex - 1]?.ed ?? -1, ctx.docsConfig.documentCompatibilityPolicy);
        }
        for (const pages of [...skeleton.skeHeaders.values(), ...skeleton.skeFooters.values()]) {
            for (const page of pages.values()) {
                updateInlineDrawingCoordsAndBorder(ctx, [page]);
            }
        }
        state.complete = true;
        state.stableLaidOutThrough = state.laidOutThrough;
    }

    getCompletedPageCount(): number | undefined {
        return this._completedPageCount;
    }

    /**
     * The pages of the bookmarks the PAGEREF fields of the body point to, as this pass laid them out: a bookmark is on
     * the page whose text holds the character it starts at. Undefined for a body without such fields.
     */
    private _measurePageReferences(ctx: ILayoutContext, pagesFinalized = false): Map<string, IPageReference> | undefined {
        const ranges = ctx.viewModel.getBody()?.customRanges ?? [];
        const names = new Set<string>();
        // the PAGE and NUMPAGES fields of the body of a Word document (getBodyPageFieldKey)
        const pageFields: ICustomRange[] = [];
        const traditional = isTraditionalDocumentCompatibility(ctx.docsConfig.documentCompatibilityPolicy);
        for (const range of ranges) {
            if (range.rangeType !== CustomRangeType.FIELD) {
                continue;
            }
            const type = String(range.properties?.fieldType ?? '').toUpperCase();
            if (type === 'PAGEREF') {
                const name = getPageReferenceBookmark(range.properties?.instruction);
                if (name) {
                    names.add(name);
                }
            } else if (traditional && (type === 'PAGE' || type === 'NUMPAGES')) {
                pageFields.push(range);
            }
        }
        if (names.size === 0 && pageFields.length === 0) {
            return undefined;
        }
        // Pages whose offsets are already those of the document are read as they are: copying every page of a long
        // document costs more than the rest of the measure.
        const measuredPages = pagesFinalized ? ctx.skeleton.pages : ctx.skeleton.pages.map(clonePageFlowForPublish);
        if (!pagesFinalized) {
            updateBlockIndex(measuredPages, -1, ctx.docsConfig.documentCompatibilityPolicy);
        }
        const pages = new Map<string, IPageReference>();
        for (const range of pageFields) {
            const key = getBodyPageFieldKey(range)!;
            if (String(range.properties?.fieldType).toUpperCase() === 'NUMPAGES') {
                pages.set(key, { pageNumber: measuredPages.length });
                continue;
            }
            const page = measuredPages.find((candidate) => candidate.st <= range.startIndex && range.startIndex <= candidate.ed);
            if (page) {
                pages.set(key, { pageNumber: page.pageNumber, pageNumberFormat: page.pageNumberFormat });
            }
        }
        for (const range of ranges) {
            const name = range.rangeType === CustomRangeType.BOOKMARK ? String(range.properties?.name ?? '') : '';
            if (!names.has(name) || pages.has(name)) {
                continue;
            }
            const page = measuredPages.find((candidate) => candidate.st <= range.startIndex && range.startIndex <= candidate.ed);
            if (page) {
                pages.set(name, { pageNumber: page.pageNumber, pageNumberFormat: page.pageNumberFormat });
            }
        }
        return pages;
    }

    /**
     * Shows the pages of the PAGEREF fields of the body in the layout just done, without doing it again, when every
     * character a field shows changes for one of the same width in its font: no line can change (the 43 pages of the
     * table of contents of the Mosaico of Golden Group keep their digits, and Queens Park has digits of one width: a
     * second layout of its 374 pages doubled the time). False when a field changes length or width, or a page has no
     * text for it: the document is laid out again.
     */
    private _applyPageReferencesInPlace(
        ctx: ILayoutContext,
        references: Map<string, IPageReference>,
        pages: IDocumentSkeletonPage[] = ctx.skeleton.pages,
        within?: [number, number]
    ): boolean {
        const ranges = (ctx.viewModel.getBody()?.customRanges ?? []).filter((range) => {
            if (range.rangeType !== CustomRangeType.FIELD) {
                return false;
            }
            // A layout of some pages only (startLayoutFromMap) shows the fields of those pages.
            if (within != null && (range.startIndex < within[0] || range.startIndex > within[1])) {
                return false;
            }
            const key = getBodyPageFieldKey(range);
            return key != null && (String(range.properties?.fieldType ?? '').toUpperCase() === 'PAGEREF' || references.has(key));
        });
        if (ranges.length === 0) {
            return true;
        }
        const fromFiles = isTraditionalDocumentCompatibility(getDocumentCompatibilityPolicy(ctx.dataModel.documentStyle.documentFlavor));
        // the glyphs of each field, in the order of the text, with the arrays that hold them
        const fields = new Map<ICustomRange, Array<{ group: IDocumentSkeletonGlyph[]; position: number }>>();
        const visit = (page: IDocumentSkeletonPage) => {
            for (const section of page.sections) {
                for (const column of section.columns) {
                    for (const line of column.lines) {
                        let index = line.st;
                        for (const divide of line.divides) {
                            divide.glyphGroup.forEach((glyph, position) => {
                                const range = glyph.count > 0
                                    ? ranges.find((candidate) => candidate.startIndex < index && index < candidate.endIndex)
                                    : undefined;
                                if (range) {
                                    const glyphs = fields.get(range) ?? [];
                                    glyphs.push({ group: divide.glyphGroup, position });
                                    fields.set(range, glyphs);
                                }
                                index += glyph.count;
                            });
                        }
                    }
                }
            }
            for (const table of page.skeTables.values()) {
                for (const row of table.rows) {
                    for (const cell of row.cells) {
                        if (cell) {
                            visit(cell);
                        }
                    }
                }
            }
        };
        pages.forEach(visit);
        const updates: Array<{ group: IDocumentSkeletonGlyph[]; position: number; content: string }> = [];
        for (const range of ranges) {
            const instruction = String(range.properties?.instruction ?? '');
            const bookmark = getBodyPageFieldKey(range);
            const page = bookmark == null ? undefined : references.get(bookmark);
            if (page == null || /\\[pP]\b/.test(instruction)) {
                continue;
            }
            const content = formatFieldNumber(page.pageNumber, page.pageNumberFormat, instruction);
            const glyphs = fields.get(range) ?? [];
            const shown = glyphs.map(({ group, position }) => group[position]);
            if (content == null || shown.length === 0 || shown.map((glyph) => glyph.content).join('') === content) {
                if (content != null && shown.length === 0) {
                    return false;
                }
                continue;
            }
            const characters = Array.from(content);
            if (characters.length !== shown.length || shown.some((glyph) => glyph.count !== 1 || Array.from(glyph.content).length !== 1)) {
                return false;
            }
            for (let k = 0; k < shown.length; k++) {
                const glyph = shown[k];
                const font = glyph.fontStyle?.fontString;
                const size = glyph.fontStyle?.fontSize ?? 0;
                if (!font || Math.abs(FontCache.measureTextWidth(characters[k], font, size, fromFiles) - FontCache.measureTextWidth(glyph.content, font, size, fromFiles)) > 1e-9) {
                    return false;
                }
                updates.push({ ...glyphs[k], content: characters[k] });
            }
        }
        for (const { group, position, content } of updates) {
            group[position] = { ...group[position], content };
        }
        return true;
    }

    private _prepareFieldCountRetry(ctx: ILayoutContext, pagesFinalized = false): ILayoutContext | null {
        // The PAGEREF fields of the body show the pages of their bookmarks: the layout is done again while they change,
        // and stops when they come back to those of a pass before.
        const references = this._measurePageReferences(ctx, pagesFinalized);
        const referencesSignature = (pages?: Map<string, IPageReference>): string => JSON.stringify(
            [...(pages ?? [])].sort(([left], [right]) => left.localeCompare(right))
        );
        const referencesChanged = referencesSignature(references) !== referencesSignature(ctx.fieldReferencePages);
        // Pages that come back to those of a pass before, or that keep changing, end the passes: the fields keep the
        // pages of the last one, with a warning.
        const referencesCycle = referencesChanged &&
            ((ctx.fieldReferenceCandidates?.has(referencesSignature(references)) ?? false) || (ctx.fieldReferenceCandidates?.size ?? 0) >= MAX_PAGE_REFERENCE_PASSES);
        if (referencesCycle) {
            warnLayout(`the pages of the PAGEREF fields did not settle in ${(ctx.fieldReferenceCandidates?.size ?? 0) + 1} layouts: they keep those of the last one`);
        }
        let referencesStable = !referencesChanged || referencesCycle;
        if (!referencesStable && references && this._applyPageReferencesInPlace(ctx, references)) {
            // the layout just done shows them: it is kept
            ctx.fieldReferencePages = references;
            referencesStable = true;
        }
        if (!ctx.hasPageCountDependentFields && !ctx.headerFooterReferenceResolver && referencesStable) {
            return null;
        }
        const referenceBodies = new Map<string, IDocumentBody>();
        if (ctx.headerFooterReferenceResolver) {
            const document = ctx.viewModel.getSnapshot();
            const measuredPages = ctx.skeleton.pages.map(clonePageFlowForPublish);
            updateBlockIndex(measuredPages, -1, ctx.docsConfig.documentCompatibilityPolicy);
            const pages = measuredPages.map((page) => ({
                start: page.st,
                end: page.ed,
                label: formatNoteNumber(page.pageNumber, page.pageNumberFormat),
                number: page.pageNumber,
                headerId: page.headerId,
                footerId: page.footerId,
            }));
            ctx.skeleton.pages.forEach((page, index) => {
                for (const [kind, id] of [['headers', page.headerId], ['footers', page.footerId]] as const) {
                    if (id) {
                        const body = ctx.headerFooterReferenceResolver!(document, kind, id, pages[index], pages);
                        if (body) {
                            referenceBodies.set(getHeaderFooterReferencePageKey(kind, id, page), body);
                        }
                    }
                }
            });
        }
        const referenceSignature = (bodies?: Map<string, IDocumentBody>): string => JSON.stringify(
            [...(bodies ?? [])].sort(([left], [right]) => left.localeCompare(right))
        );
        const pageNumbers = new Map<string, IHeaderFooterFieldPageNumber[]>();
        for (const page of ctx.skeleton.pages) {
            for (const [story, id] of [['header', page.headerId], ['footer', page.footerId]] as const) {
                const trees = story === 'header' ? ctx.docsConfig.headerTreeMap : ctx.docsConfig.footerTreeMap;
                if (!id || !trees?.get(id)?.getBody()?.customRanges?.some((range) =>
                    range.rangeType === CustomRangeType.FIELD && range.properties?.fieldType === 'PAGE')) {
                    continue;
                }
                const key = JSON.stringify([story, id]);
                const numbers = pageNumbers.get(key) ?? [];
                if (!numbers.some((number) => number.pageNumber === page.pageNumber && number.pageNumberFormat === page.pageNumberFormat)) {
                    numbers.push({ pageNumber: page.pageNumber, pageNumberFormat: page.pageNumberFormat });
                }
                pageNumbers.set(key, numbers);
            }
        }
        const signature = (numbers?: Map<string, IHeaderFooterFieldPageNumber[]>): string => JSON.stringify(
            [...(numbers ?? [])].sort(([left], [right]) => left.localeCompare(right))
                .map(([key, values]) => [key, values.map((value) => JSON.stringify(value)).sort()])
        );
        const countStable = !ctx.hasPageCountDependentFields || (ctx.fieldPageCount === ctx.skeleton.pages.length && signature(ctx.headerFooterFieldPageNumbers) === signature(pageNumbers));
        if (countStable && referencesStable && referenceSignature(ctx.headerFooterReferenceBodies) === referenceSignature(referenceBodies)) {
            return null;
        }
        const retry = this._prepareLayoutContext();
        retry.fieldReferencePages = referencesStable ? ctx.fieldReferencePages : references;
        retry.fieldReferenceCandidates = new Set([...(ctx.fieldReferenceCandidates ?? []), referencesSignature(ctx.fieldReferencePages)]);
        retry.fieldPageCount = ctx.skeleton.pages.length;
        retry.headerFooterFieldPageNumbers = pageNumbers;
        retry.headerFooterReferenceBodies = referenceBodies;
        retry.headerFooterMinimumMargins = ctx.headerFooterMinimumMargins;
        retry.fieldCountCandidates = ctx.fieldCountCandidates ?? new Set();
        if (ctx.fieldPageCount != null && !ctx.fieldPageCountCarried) {
            retry.fieldCountCandidates.add(ctx.fieldPageCount);
        }
        if (referenceBodies.size || ctx.headerFooterReferenceBodies?.size) {
            retry.headerFooterReferenceCandidates = ctx.headerFooterReferenceCandidates ?? new Set();
            if (!ctx.fieldPageCountCarried) {
                retry.headerFooterReferenceCandidates.add(JSON.stringify([ctx.fieldPageCount, signature(ctx.headerFooterFieldPageNumbers), referenceSignature(ctx.headerFooterReferenceBodies)]));
            }
            retry.fieldCountCycle = ctx.fieldCountCycle || retry.headerFooterReferenceCandidates.has(JSON.stringify([retry.fieldPageCount, signature(pageNumbers), referenceSignature(referenceBodies)]));
        } else {
            retry.fieldCountCycle = ctx.fieldCountCycle || retry.fieldCountCandidates.has(retry.fieldPageCount);
        }
        return retry;
    }

    private _prepareLayoutContext(): ILayoutContext {
        const viewModel = this.getViewModel();
        const dataModel = viewModel.getDataModel();
        const { headerTreeMap, footerTreeMap } = viewModel.getHeaderFooterTreeMap();
        const snapshot = viewModel.getSnapshot();
        const { documentStyle, lists: customLists = {} } = snapshot;
        // the text boxes that fit their text take its size before anything is placed
        const drawings = documentStyle.documentFlavor === DocumentFlavor.TRADITIONAL
            ? fitTextBoxes(snapshot.drawings, snapshot, this._localeService)
            : snapshot.drawings;
        const lists = {
            ...PRESET_LIST_TYPE,
            ...customLists,
        };
        const {
            paragraphLineGapDefault = 0,
            defaultTabStop = 10.5,
            textStyle = {},
            adjustLineHeightInTable = BooleanNumber.FALSE,
        } = documentStyle;

        const docsConfig: IDocsConfig = {
            lineGap: this._lineGap,
            headerTreeMap,
            footerTreeMap,
            lists,
            drawings,

            localeService: this._localeService,
            documentCompatibilityPolicy: getDocumentCompatibilityPolicy(
                documentStyle.documentFlavor,
                documentStyle.fontMetricScaleEnabled !== BooleanNumber.FALSE
            ),
            paragraphLineGapDefault,
            defaultTabStop,
            documentTextStyle: textStyle,
            adjustLineHeightInTable,
        };

        const skeleton = getNullSkeleton();

        const { skeHeaders, skeFooters, skeListLevel, drawingAnchor } = skeleton;

        const skeletonResourceReference: ISkeletonResourceReference = {
            skeHeaders,
            skeFooters,
            skeListLevel,
            drawingAnchor,
        };

        const hasPageCountDependentFields = [...headerTreeMap.values(), ...footerTreeMap.values()].some((story) =>
            story.getBody()?.customRanges?.some((range) => range.rangeType === CustomRangeType.FIELD &&
                (range.properties?.fieldType === 'NUMPAGES' || range.properties?.fieldType === 'PAGE')));
        const headerFooterReferenceResolver = hasDocumentHeaderFooterReferenceLayout(dataModel)
            ? getDocumentHeaderFooterReferenceResolver(dataModel)
            : undefined;
        const ctx: ILayoutContext = {
            fieldPageCount: this.getCompletedPageCount(),
            fieldReferencePages: this._completedReferencePages,
            hasPageCountDependentFields,
            headerFooterMinimumMargins: hasPageCountDependentFields || headerFooterReferenceResolver ? new Map() : undefined,
            headerFooterReferenceResolver,
            viewModel,
            dataModel,
            noteReferences: resolveNoteReferences(dataModel.getSnapshot()),
            skeleton,
            skeletonResourceReference,
            docsConfig,
            modernPageWidth: this._modernPageWidth,
            modernHorizontalMargin: this._modernHorizontalMargin,
            layoutStartPointer: {
                '': null, // '' is the main document.
            },
            isDirty: false,
            floatObjectsCache: new Map(),
            paragraphConfigCache: new Map(),
            sectionBreakConfigCache: new Map(),
            paragraphsOpenNewPage: new Set(),
            paginationMetrics: {
                constrainedParagraphs: 0,
                noConstraintParagraphs: 0,
                measuredLineCount: 0,
                retryCount: 0,
                movedLineCount: 0,
                keepNextScanCount: 0,
                peakCheckpointLineCount: 0,
            },
            hyphen: this._hyphen,
            languageDetector: this._languageDetector,
        };
        if (ctx.noteReferences?.size && documentStyle.documentFlavor === DocumentFlavor.TRADITIONAL) {
            ctx.footnoteLayout = new DocumentFootnoteLayout(ctx);
            ctx.endnoteLayout = new DocumentEndnoteLayout(ctx);
        }
        if (documentStyle.documentFlavor === DocumentFlavor.TRADITIONAL) {
            // The layout map writes down the state before the blocks that begin a page (layout-map.ts).
            recordBodyBlockStates(ctx);
        }
        return ctx;
    }

    /**
     * \v COLUMN_BREAK
     * \f PAGE_BREAK
     * \0 DOCS_END
     * \t TAB
     *
     * Needs to be changed：
     * \r PARAGRAPH
     * \n SECTION_BREAK
     *
     * \b customBlock: Scenarios where customBlock, images, mentions, etc. do not participate in the document flow.
     *
     * Table
     * \x1A table start
     * \x1B table row start
     * \x1C table cell start
     * \x1D table cell end
     * \x1E table row end
     * \x1F table end
     *
     * Special ranges within the document flow:：hyperlinks，field，structured document tags， bookmark，comment
     * \x1F customRange start
     * \x1E customRange end
     *
     * Split the document according to SectionBreak and perform layout calculations.
     * @returns view model: skeleton
     */

    private _createSkeleton(ctx: ILayoutContext, _bounds?: IViewportInfo): IDocumentSkeletonCached {
        const retries = new Map<number, number>();
        while (true) {
            this._createSkeletonPass(ctx);
            const anchor = ctx.layoutStartPointer[''];
            if (!ctx.isDirty || anchor == null || (retries.get(anchor) ?? 0) >= 10) {
                break;
            }
            // Bound retries at the same paragraph, not across independent reflows
            // throughout a long document. Iterate instead of growing the call stack.
            retries.set(anchor, (retries.get(anchor) ?? 0) + 1);
            resetContext(ctx);
        }
        const { skeleton, viewModel } = ctx;
        // Calculate page and section position information
        removeDupPages(ctx);
        if (ctx.footnoteLayout) {
            const sections = viewModel.getChildren();
            const config = ctx.sectionBreakConfigCache.get(sections[sections.length - 1]?.endIndex ?? -1)
                ?? prepareSectionBreakConfig(ctx, sections.length - 1);
            ctx.footnoteLayout.finish(skeleton.pages, config);
        }
        updateBlockIndex(skeleton.pages, -1, ctx.docsConfig.documentCompatibilityPolicy);
        mergeContinuousDuplicatePages(
            skeleton.pages,
            ctx.dataModel.documentStyle.documentFlavor === DocumentFlavor.MODERN
        );
        if (ctx.dataModel.documentStyle.documentFlavor === DocumentFlavor.MODERN) {
            layoutPagelessDocumentNotes(ctx, prepareSectionBreakConfig(ctx, viewModel.getChildren().length - 1));
        }
        // Calculate inline drawing position and update.
        updateInlineDrawingCoordsAndBorder(ctx, skeleton.pages);
        for (const hSkeMap of skeleton.skeHeaders.values()) {
            for (const page of hSkeMap.values()) {
                updateInlineDrawingCoordsAndBorder(ctx, [page]);
            }
        }
        for (const fSkeMap of skeleton.skeFooters.values()) {
            for (const page of fSkeMap.values()) {
                updateInlineDrawingCoordsAndBorder(ctx, [page]);
            }
        }
        setPageParent(skeleton.pages, skeleton);

        return skeleton;
    }

    private _createSkeletonPass(ctx: ILayoutContext): void {
        const { viewModel, skeleton, skeletonResourceReference } = ctx;

        const allSkeletonPages = skeleton.pages;

        let startSectionIndex = 0;

        const layoutAnchor = ctx.layoutStartPointer[''];

        // Reset layoutStartPointer.
        ctx.layoutStartPointer[''] = null;

        if (layoutAnchor != null) {
            for (let sectionIndex = 0; sectionIndex < viewModel.getChildren().length; sectionIndex++) {
                const sectionNode = viewModel.getChildren()[sectionIndex];
                const { endIndex, startIndex } = sectionNode;
                if (layoutAnchor >= startIndex && layoutAnchor <= endIndex) {
                    startSectionIndex = sectionIndex;
                    break;
                }
            }
        }

        // Loop the sections with the start section index.
        for (let i = startSectionIndex, len = viewModel.getChildren().length; i < len; i++) {
            const sectionNode = viewModel.getChildren()[i];
            const sectionLayoutAnchor = i === startSectionIndex ? layoutAnchor : null;
            const sectionBreakConfig = prepareSectionBreakConfig(ctx, i);
            const { sectionType, columnProperties, columnSeparatorType, sectionTypeNext, pageNumberStart = 1, evenAndOddHeaders } = sectionBreakConfig;
            const explicitPageNumberStart = viewModel.getSectionBreak(sectionNode.endIndex)?.pageNumberStart;
            const effectiveSectionType = getEffectiveSectionType(sectionType);

            let curSkeletonPage = getLastPage(allSkeletonPages);
            let reuseCurrentPage = false;
            let reuseNextColumn = false;

            sectionBreakConfig.pageNumberStart = getSectionPageNumberStart(ctx, i, curSkeletonPage, sectionBreakConfig);

            ctx.sectionBreakConfigCache.set(sectionNode.endIndex, sectionBreakConfig);

            if (
                effectiveSectionType === SectionType.NEXT_COLUMN &&
                sectionLayoutAnchor == null &&
                curSkeletonPage != null &&
                hasCompatiblePageGeometry(curSkeletonPage, sectionBreakConfig)
            ) {
                updateBlockIndex(allSkeletonPages, -1, ctx.docsConfig.documentCompatibilityPolicy);
                reuseNextColumn = this._addNewSectionByNextColumn(
                    curSkeletonPage,
                    columnProperties!,
                    columnSeparatorType!
                );
            }

            const reuseExplicitPageBreak =
                sectionLayoutAnchor == null &&
                (effectiveSectionType === SectionType.NEXT_PAGE || effectiveSectionType === SectionType.CONTINUOUS) &&
                curSkeletonPage?.breakType === BreakType.PAGE &&
                hasOnlyExplicitPageBoundaryMarkers(curSkeletonPage);
            const hasCompatibleContinuousPage =
                effectiveSectionType === SectionType.CONTINUOUS &&
                !reuseExplicitPageBreak &&
                curSkeletonPage != null &&
                hasCompatiblePhysicalPage(curSkeletonPage, sectionBreakConfig);
            if (hasCompatibleContinuousPage) {
                updateBlockIndex(allSkeletonPages, -1, ctx.docsConfig.documentCompatibilityPolicy);
            }

            if (
                hasCompatibleContinuousPage &&
                curSkeletonPage != null &&
                (sectionLayoutAnchor != null || hasAvailableContinuousSectionSpace(curSkeletonPage))
            ) {
                if (sectionLayoutAnchor != null) {
                    this._restoreContinuousSection(curSkeletonPage, columnProperties!, columnSeparatorType!);
                } else {
                    this._addNewSectionByContinuous(curSkeletonPage, columnProperties!, columnSeparatorType!);
                }
                reuseCurrentPage = true;
            } else if (reuseNextColumn) {
                reuseCurrentPage = true;
            } else if (sectionLayoutAnchor == null || curSkeletonPage == null) {
                const previousSkeletonPage = allSkeletonPages[allSkeletonPages.length - 2];
                const reuseOverflowedSectionBoundary =
                    effectiveSectionType === SectionType.NEXT_PAGE &&
                    curSkeletonPage?.breakType === BreakType.SECTION &&
                    previousSkeletonPage?.sectionId === curSkeletonPage.sectionId &&
                    hasOnlyExplicitPageBoundaryMarkers(curSkeletonPage);
                const reuseBoundaryPage = reuseExplicitPageBreak || reuseOverflowedSectionBoundary;
                let nextPageNumber = reuseBoundaryPage
                    ? explicitPageNumberStart ?? curSkeletonPage.pageNumber
                    : curSkeletonPage == null
                        ? pageNumberStart
                        : explicitPageNumberStart ?? getNextSkeletonPageNumber(curSkeletonPage, sectionBreakConfig);
                if (reuseBoundaryPage) {
                    allSkeletonPages.pop();
                }
                if (
                    curSkeletonPage != null &&
                    effectiveSectionType === SectionType.NEXT_PAGE &&
                    explicitPageNumberStart != null &&
                    evenAndOddHeaders === 1 &&
                    (allSkeletonPages.length + 1) % 2 !== explicitPageNumberStart % 2
                ) {
                    allSkeletonPages.push(createSkeletonPage(
                        ctx,
                        { ...sectionBreakConfig, headerIds: {}, footerIds: {} },
                        skeletonResourceReference,
                        curSkeletonPage.pageNumber + 1
                    ));
                }
                if (
                    curSkeletonPage != null &&
                    (effectiveSectionType === SectionType.EVEN_PAGE || effectiveSectionType === SectionType.ODD_PAGE) &&
                    !isTargetPageParity(nextPageNumber, effectiveSectionType)
                ) {
                    const fillerPage = createSkeletonPage(
                        ctx,
                        { ...sectionBreakConfig, headerIds: {}, footerIds: {} },
                        skeletonResourceReference,
                        nextPageNumber
                    );
                    allSkeletonPages.push(fillerPage);
                    nextPageNumber++;
                }
                sectionBreakConfig.pageNumberStart = nextPageNumber;
                curSkeletonPage = createSkeletonPage(
                    ctx,
                    sectionBreakConfig,
                    skeletonResourceReference,
                    nextPageNumber
                );
            }

            // Calculate page layout, block structure
            const { pages } = dealWithSection(
                ctx,
                viewModel,
                sectionNode,
                curSkeletonPage,
                sectionBreakConfig,
                sectionLayoutAnchor
            );

            const nextColumnProperties = i + 1 < len
                ? prepareSectionBreakConfig(ctx, i + 1).columnProperties ?? []
                : [];
            if (
                sectionTypeNext === SectionType.CONTINUOUS &&
                columnProperties!.length > 0 &&
                !hasSameColumnGeometry(columnProperties!, nextColumnProperties)
            ) {
                balanceFinalContinuousColumnSection(pages.at(-1) ?? curSkeletonPage);
            }

            if (reuseCurrentPage) {
                const reusedFirstPage = pages.shift();
                if (reusedFirstPage && allSkeletonPages.length > 0) {
                    allSkeletonPages[allSkeletonPages.length - 1] = reusedFirstPage;
                }
            }

            allSkeletonPages.push(...pages);
            ctx.endnoteLayout?.finishSection(allSkeletonPages, i, sectionBreakConfig);

            // The page needs to be reflowed due to floating objects.
            if (ctx.isDirty) {
                break;
            }
        }
    }

    // A page with multiple sections only occurs in SectionType.CONTINUOUS
    private _addNewSectionByContinuous(
        curSkeletonPage: IDocumentSkeletonPage,
        columnProperties: ISectionColumnProperties[],
        columnSeparatorType: ColumnSeparatorType
    ) {
        const sections = curSkeletonPage.sections;
        const lastSection = sections[sections.length - 1];
        const {
            pageWidth,
            pageHeight,
            marginTop: curPageMT,
            marginBottom: curPageMB,
            marginLeft: curPageML,
            marginRight: curPageMR,
        } = curSkeletonPage;
        const pageContentWidth = pageWidth - curPageML - curPageMR;
        const pageContentHeight = pageHeight - curPageMT - curPageMB;
        const lastSectionBottom = Math.max((lastSection?.top || 0) + (lastSection?.height || 0), getEndnoteFlowBottom(curSkeletonPage));
        const newSection = createSkeletonSection(
            columnProperties,
            columnSeparatorType,
            lastSectionBottom,
            0,
            pageContentWidth,
            pageContentHeight - lastSectionBottom
        );
        newSection.parent = curSkeletonPage;
        sections.push(newSection);
    }

    private _addNewSectionByNextColumn(
        curSkeletonPage: IDocumentSkeletonPage,
        columnProperties: ISectionColumnProperties[],
        columnSeparatorType: ColumnSeparatorType
    ): boolean {
        const currentColumn = getLastNotFullColumnInfo(curSkeletonPage);
        const nextColumnIndex = currentColumn == null ? 0 : currentColumn.index + 1;
        const columnCount = columnProperties.length || 1;
        if (nextColumnIndex >= columnCount) {
            return false;
        }

        const {
            pageWidth,
            pageHeight,
            marginTop,
            marginBottom,
            marginLeft,
            marginRight,
        } = curSkeletonPage;
        const sectionTop = curSkeletonPage.sections[curSkeletonPage.sections.length - 1]?.top ?? 0;
        const newSection = createSkeletonSection(
            columnProperties,
            columnSeparatorType,
            sectionTop,
            0,
            pageWidth - marginLeft - marginRight,
            pageHeight - marginTop - marginBottom - sectionTop
        );
        newSection.columns.slice(0, nextColumnIndex).forEach((column) => {
            column.isFull = true;
        });
        newSection.parent = curSkeletonPage;
        curSkeletonPage.sections.push(newSection);
        return true;
    }

    private _restoreContinuousSection(
        curSkeletonPage: IDocumentSkeletonPage,
        columnProperties: ISectionColumnProperties[],
        columnSeparatorType: ColumnSeparatorType
    ) {
        const section = curSkeletonPage.sections[curSkeletonPage.sections.length - 1];
        if (section == null) {
            return;
        }

        const pageContentWidth = curSkeletonPage.pageWidth - curSkeletonPage.marginLeft - curSkeletonPage.marginRight;
        const pageContentHeight = curSkeletonPage.pageHeight - curSkeletonPage.marginTop - curSkeletonPage.marginBottom;
        const restoredSection = createSkeletonSection(
            columnProperties,
            columnSeparatorType,
            section.top,
            0,
            pageContentWidth,
            pageContentHeight - section.top
        );

        for (const column of restoredSection.columns.slice(section.columns.length)) {
            column.parent = section;
            section.columns.push(column);
        }
        section.colCount = restoredSection.colCount;
        section.height = restoredSection.height;
    }

    private _findNodeByIndex(charIndex: number, segmentId = '', segmentPageIndex = -1, preferLeadingProjection = false) {
        const skeletonData = this.getSkeletonData();

        if (skeletonData == null) {
            return;
        }

        const { pages, skeFooters, skeHeaders } = skeletonData;
        // Unlike repeated headers/footers, a note offset identifies one
        // fragment. Its previous physical page is only a presentation hint.
        const isRepeatedSegment = segmentId !== '' && (skeHeaders.has(segmentId) || skeFooters.has(segmentId));

        for (const page of pages) {
            const curPageIndex = pages.indexOf(page);
            if (isRepeatedSegment && segmentPageIndex >= 0 && curPageIndex !== segmentPageIndex) {
                continue;
            }

            const { pageWidth } = page;
            let segmentPage = page;

            if (segmentId) {
                const maybeHeaderSke = skeHeaders.get(segmentId)?.get(page.headerLayoutKey ?? pageWidth);
                const maybeFooterSke = skeFooters.get(segmentId)?.get(page.footerLayoutKey ?? pageWidth);
                const note = page.notes?.find((fragment) => fragment.noteId === segmentId &&
                    fragment.page.st <= charIndex && charIndex <= fragment.page.ed);
                if (note) {
                    segmentPage = note.page;
                } else if (maybeHeaderSke) {
                    segmentPage = maybeHeaderSke;
                } else if (maybeFooterSke) {
                    segmentPage = maybeFooterSke;
                } else {
                    continue;
                }
                segmentPage = resolveMostSpecificPageByCharIndex(segmentPage, charIndex);
            } else {
                segmentPage = resolveMostSpecificPageByCharIndex(page, charIndex);
            }

            const { sections, st, ed } = segmentPage;
            const segmentPageParent = segmentPage.parent as { page?: IDocumentSkeletonPage; parent?: { columnGroupId?: string } } | undefined;
            const isColumnSegmentPage = segmentId === '' &&
                segmentPageParent?.page === segmentPage &&
                segmentPageParent.parent?.columnGroupId;

            if (charIndex < st || charIndex > ed + Number(preferLeadingProjection)) {
                if (isColumnSegmentPage) {
                    const boundary = getBoundaryGlyphInPage(segmentPage, charIndex >= ed);

                    if (boundary) {
                        return {
                            page: segmentPage,
                            pageType: segmentPage.type,
                            segmentPageIndex,
                            ...boundary,
                        };
                    }
                }

                continue;
            }

            for (const section of sections) {
                const { columns, st, ed } = section;

                if (charIndex < st || charIndex > ed + Number(preferLeadingProjection)) {
                    continue;
                }

                for (const column of columns) {
                    const { lines, st, ed } = column;

                    if (charIndex < st || charIndex > ed + Number(preferLeadingProjection)) {
                        continue;
                    }

                    for (const line of lines) {
                        const { divides, st, ed } = line;
                        const divideLength = divides.length;

                        if (charIndex < st || charIndex > ed + Number(preferLeadingProjection)) {
                            continue;
                        }

                        for (let i = 0; i < divideLength; i++) {
                            const divide = divides[i];
                            const { glyphGroup, st, ed } = divide;

                            if (charIndex < st || charIndex > ed + Number(preferLeadingProjection)) {
                                continue;
                            }

                            // Some glyph.content's length maybe great than 1, so the charIndex is not equal to glyphIndex.
                            let delta = charIndex - st;

                            for (const glyph of glyphGroup) {
                                // Expanded reference text can paint several glyphs at one source boundary.
                                const isLeadingProjection = preferLeadingProjection && delta === 0 &&
                                    glyph.referenceSourceBoundary === true && Boolean(glyph.content?.length);
                                delta -= glyph.count;

                                if (delta < 0 || isLeadingProjection) {
                                    return {
                                        page: segmentPage,
                                        pageType: segmentPage.type,
                                        section,
                                        column,
                                        line,
                                        divide,
                                        glyph,
                                        segmentPageIndex: segmentId ? curPageIndex : segmentPageIndex,
                                    };
                                }
                            }
                        }
                    }
                }
            }

            if (isColumnSegmentPage) {
                const boundary = getBoundaryGlyphInPage(segmentPage, charIndex >= segmentPage.ed);

                if (boundary) {
                    return {
                        page: segmentPage,
                        pageType: segmentPage.type,
                        segmentPageIndex,
                        ...boundary,
                    };
                }
            }
        }
    }
}
