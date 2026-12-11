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

import { DataStreamTreeNodeType } from '@univerjs/core';
import type { IDocumentSkeletonBullet, IDocumentSkeletonCached, IDocumentSkeletonPage, IParagraphList } from '../../../basics/i-document-skeleton-cached';
import type { DataStreamTreeNode } from '../view-model/data-stream-tree-node';
import type { IPageReference } from './header-footer-field';
import type { IHeaderFooterFieldPageNumber, ILayoutContext } from './tools';
import { DocumentSkeletonPageType } from '../../../basics/i-document-skeleton-cached';
import { getDrawingAnchorClearCount } from './tools';

/**
 * The layout map of a paginated document: plain JSON, written after a complete layout, from which a page can be shown
 * without laying out the pages before it (DocumentSkeleton.getLayoutMap, startLayoutFromMap).
 *
 * A page has a clean start when the layout can begin at its first line from data alone:
 * - the page begins a top-level block of the body (a paragraph, or a table at its first row), and the page before it
 *   ends before that block: no paragraph, table or row goes on from the page before;
 * - no note goes on from the page before (the notes of the page all begin on it), and the page holds one section;
 * - the first line of the page has no paragraph borders, which join those of the line before it;
 * - the document has no endnotes, no references resolved by the host and no cycle of its page count.
 * What the layout carries across the boundary is then written down: the section and the block, the page number and
 * the number the section starts at, the page's break, the counters of the lists, and, for the whole document, what
 * the fields of the stories and of the body showed (the page count, the page numbers of each story, the pages of the
 * PAGEREF bookmarks).
 */
export const DOCUMENT_LAYOUT_MAP_VERSION = 1;

/** Page size and margins: [pageWidth, pageHeight, marginTop, marginBottom, marginLeft, marginRight]. */
export type DocumentLayoutMapGeometry = [number, number, number, number, number, number];

/** A start between two rows of a table of the body that goes on from the page before (startLayoutFromMap). */
export interface IDocumentLayoutMapRowStart extends Omit<ITableRowStart, 'opening' | 'keptWithParagraph'> {
    /** The page the table starts on. */
    tablePage: number;
}

export interface IDocumentLayoutMapStart {
    /** Present for a start between two rows of a table: the table is the block, and goes on from this row. */
    tableRow?: IDocumentLayoutMapRowStart;
    /** The section of the body and the index of the block in it (DataStreamTreeNode children). */
    section: number;
    block: number;
    /** The number the section's pages start at, as the layout resolved it. */
    pageNumberStart: number;
    /** How the page was opened (BreakType) and the flags of an explicit or a natural page break. */
    breakType: number;
    explicitPageBreak?: boolean;
    naturalPageOverflow?: boolean;
    /** The counters of the lists before the block: an index into IDocumentLayoutMap.lists. */
    lists: number;
}

export interface IDocumentLayoutMapPage {
    /** The first and last offsets of the body on the page. */
    st: number;
    ed: number;
    /** The page number as the page prints it, and its format. */
    number: number;
    format?: string;
    /** Index into IDocumentLayoutMap.geometries. */
    geometry: number;
    sectionId?: string;
    /** Present when the page has a clean start. */
    start?: IDocumentLayoutMapStart;
}

/** The counters of the lists: for each list, for each level, its last item (the paragraph's offset and its bullet). */
export type DocumentLayoutMapLists = Array<[string, Array<[number, IDocumentSkeletonBullet] | null>]>;

export interface IDocumentLayoutMap {
    version: typeof DOCUMENT_LAYOUT_MAP_VERSION;
    pageCount: number;
    geometries: DocumentLayoutMapGeometry[];
    pages: IDocumentLayoutMapPage[];
    /** What the pages depend on across the document. */
    fields: {
        /** The page count the stories' NUMPAGES fields show (undefined when the layout did not need it). */
        pageCount?: number;
        /** The page numbers each story with a PAGE field is fitted against ([story, id] keys). */
        storyPageNumbers: Array<[string, IHeaderFooterFieldPageNumber[]]>;
        /** The pages of the PAGEREF bookmarks and of the body's PAGE and NUMPAGES fields. */
        references?: Array<[string, IPageReference]>;
        /**
         * The pages the body was laid out with, when the layout then changed the digits of the fields in place to
         * `references` (calculate() keeps a body whose fields change for digits of the same width).
         */
        bodyReferences?: Array<[string, IPageReference]> | null;
    };
    lists: DocumentLayoutMapLists[];
}

/** The layout state recorded before each top-level block of the body (DocumentSkeleton keeps it per skeleton). */
export interface IBodyBlockState {
    lists: Map<string, IParagraphList[][]>;
    /** How many times the layout had cleared the anchors of the drawings before the block (resetContext). */
    anchorClears?: number;
}

/** The states recorded by the layout of a body, by the offset of the block they precede. */
/**
 * The state of the slices of a table of the body when a row is first measured (block/table.ts), the last pass of the
 * table writing it down: what a layout from that row needs to lay out the following rows as the table did.
 */
export interface ITableRowStart {
    row: number;
    /** The room the table's slices were laid out for on its first page. */
    room: number;
    rowTop: number;
    tableWidth: number;
    remainHeight: number;
    slicePageHeight?: number;
    slicePageOffset?: number;
    sliceRoom?: number;
    rowOpensNextPage?: number;
    repeatRowsHeight: number;
    fromCurrentPage?: boolean;
    /** The slice the row is measured in: its index, first row, number of rows and height. */
    sliceIndex: number;
    sliceFirstRow: number | null;
    sliceRows: number;
    sliceHeight: number;
    /** Whether the table was measured whole before its slices (its rows can be taken whole), and had a page break. */
    precomputed: boolean;
    precomputedPageBreak: boolean;
    /** The rows that open a page of their own and the rows kept with the paragraph after the table, in that pass. */
    opening: number;
    keptWithParagraph: boolean;
}

export interface IBodyBlockStates {
    viewModel: unknown;
    blocks: Map<number, IBodyBlockState>;
    /** For each table of the body (by its start), the state when each of its rows is first measured. */
    tableRows: Map<number, Map<number, ITableRowStart>>;
    /**
     * For each table of the body (by its start), the counters of the lists before each of its rows is measured whole,
     * which is where the items of its cells are counted (createTableSkeleton, then its slices take them).
     */
    tableRowLists: Map<number, Map<number, Map<string, IParagraphList[][]>>>;
    /** For each table of the body (by its start), each row measured whole: its height, and whether a cell breaks the page. */
    tableRowMeasures: Map<number, Map<number, { height: number; pageBreak: boolean }>>;
    /**
     * For each table of the body (by its start), the rows its slices laid out again for their notes, which took the items
     * of their cells, and of the cells after them, off the counters of the lists (rollbackListCache).
     */
    tableListRollbacks: Map<number, Set<number>>;
    /** The pages of the PAGEREF bookmarks the pass laid the body out with (it may change them in place after). */
    references?: Map<string, IPageReference>;
}

const bodyBlockStates = new WeakMap<IDocumentSkeletonCached, IBodyBlockStates>();

/** Starts recording the state before each top-level block of the body that `ctx` lays out. */
export function recordBodyBlockStates(ctx: ILayoutContext): void {
    const states: IBodyBlockStates = { viewModel: ctx.viewModel, blocks: new Map(), tableRows: new Map(), tableRowLists: new Map(), tableRowMeasures: new Map(), tableListRollbacks: new Map() };
    bodyBlockStates.set(ctx.skeleton, states);
    ctx.bodyBlockStates = states;
}

export function getBodyBlockStates(skeleton: IDocumentSkeletonCached): IBodyBlockStates | undefined {
    return bodyBlockStates.get(skeleton);
}

/** The counters of the lists of a layout: the last item of each level, copied. */
function copyListCounters(levels: Map<string, IParagraphList[][]>): Map<string, IParagraphList[][]> {
    const lists = new Map<string, IParagraphList[][]>();
    for (const [listId, items] of levels) {
        lists.set(listId, items.map((level) => (level?.length ? [level[level.length - 1]] : [])));
    }
    return lists;
}

/** Records the counters of the lists before a top-level block of the body: the last item of each level, copied. */
export function recordBodyBlockState(ctx: ILayoutContext, block: DataStreamTreeNode): void {
    const states = ctx.bodyBlockStates;
    const levels = ctx.skeletonResourceReference.skeListLevel;
    if (states == null || levels == null || states.viewModel !== ctx.viewModel) {
        return;
    }
    if (states.blocks.size === 0) {
        states.references = ctx.fieldReferencePages;
    }
    states.blocks.set(block.startIndex, { lists: copyListCounters(levels), anchorClears: getDrawingAnchorClearCount(ctx.skeleton.drawingAnchor) });
}

/** Records the counters of the lists before a row of a table of the body is measured whole (IBodyBlockStates.tableRowLists). */
export function recordTableRowLists(ctx: ILayoutContext, tableStart: number, row: number): void {
    const states = ctx.bodyBlockStates;
    const levels = ctx.skeletonResourceReference.skeListLevel;
    if (states == null || levels == null || states.viewModel !== ctx.viewModel) {
        return;
    }
    let rows = states.tableRowLists.get(tableStart);
    if (rows == null) {
        rows = new Map();
        states.tableRowLists.set(tableStart, rows);
    }
    rows.set(row, copyListCounters(levels));
}

/** Where a top-level block begins in the flow of the body: a table at its first row. */
export function getBlockFlowStart(block: DataStreamTreeNode): number {
    return block.children.length === 1 && block.children[0].nodeType === DataStreamTreeNodeType.TABLE
        ? block.children[0].startIndex
        : block.startIndex;
}

export function serializeListState(lists: Map<string, IParagraphList[][]>): DocumentLayoutMapLists {
    return [...lists].map(([listId, levels]) => [
        listId,
        levels.map((level) => {
            const last = level?.[level.length - 1];
            return last == null ? null : [last.paragraph.startIndex, JSON.parse(JSON.stringify(last.bullet))];
        }),
    ]);
}

/** The geometry of a page as the map keeps it. */
export function getPageGeometry(page: IDocumentSkeletonPage): DocumentLayoutMapGeometry {
    return [page.pageWidth, page.pageHeight, page.marginTop, page.marginBottom, page.marginLeft, page.marginRight];
}

/** A page that stands for one the map describes: its size and offsets, no content. */
export function createMapPlaceholderPage(entry: IDocumentLayoutMapPage, geometry: DocumentLayoutMapGeometry): IDocumentSkeletonPage {
    const [pageWidth, pageHeight, marginTop, marginBottom, marginLeft, marginRight] = geometry;
    return {
        sections: [],
        headerId: '',
        footerId: '',
        pageWidth,
        pageHeight,
        marginTop,
        marginBottom,
        marginLeft,
        marginRight,
        originMarginTop: marginTop,
        originMarginBottom: marginBottom,
        pageNumber: entry.number,
        pageNumberStart: entry.start?.pageNumberStart ?? 1,
        pageNumberFormat: entry.format as IDocumentSkeletonPage['pageNumberFormat'],
        sectionId: entry.sectionId,
        width: pageWidth,
        height: pageHeight,
        st: entry.st,
        ed: entry.ed,
        skeDrawings: new Map(),
        skeTables: new Map(),
        skeColumnGroups: new Map(),
        type: DocumentSkeletonPageType.BODY,
        segmentId: '',
        isLayoutPlaceholder: true,
    } as unknown as IDocumentSkeletonPage;
}

/** Whether a laid-out page is the one the map describes: same offsets, number and geometry. */
export function matchesMapPage(page: IDocumentSkeletonPage, entry: IDocumentLayoutMapPage, geometry: DocumentLayoutMapGeometry): boolean {
    return page.st === entry.st &&
        page.ed === entry.ed &&
        page.pageNumber === entry.number &&
        JSON.stringify(getPageGeometry(page)) === JSON.stringify(geometry);
}

/** Records the state of a table of the body when one of its rows is first measured (layout-map.ts, ITableRowStart). */
export function recordTableRowStart(ctx: ILayoutContext, tableStart: number, start: ITableRowStart): void {
    const states = ctx.bodyBlockStates;
    if (states == null || states.viewModel !== ctx.viewModel) {
        return;
    }
    let rows = states.tableRows.get(tableStart);
    if (rows == null) {
        rows = new Map();
        states.tableRows.set(tableStart, rows);
    }
    rows.set(start.row, start);
}

/** Records a row of a table of the body measured whole (IBodyBlockStates.tableRowMeasures). */
export function recordTableRowMeasure(ctx: ILayoutContext, tableStart: number, row: number, height: number, pageBreak: boolean): void {
    const states = ctx.bodyBlockStates;
    if (states == null || states.viewModel !== ctx.viewModel) {
        return;
    }
    let rows = states.tableRowMeasures.get(tableStart);
    if (rows == null) {
        rows = new Map();
        states.tableRowMeasures.set(tableStart, rows);
    }
    rows.set(row, { height, pageBreak });
}

/** Records a row of a table of the body whose items a slice took off the counters of the lists (tableListRollbacks). */
export function recordTableListRollback(ctx: ILayoutContext, tableStart: number, row: number): void {
    const states = ctx.bodyBlockStates;
    if (states == null || states.viewModel !== ctx.viewModel) {
        return;
    }
    let rows = states.tableListRollbacks.get(tableStart);
    if (rows == null) {
        rows = new Set();
        states.tableListRollbacks.set(tableStart, rows);
    }
    rows.add(row);
}
