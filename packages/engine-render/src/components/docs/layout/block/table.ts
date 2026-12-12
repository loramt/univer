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

import type { IDocumentData, INumberUnit, ITable, ITableCell, ITableCellBorder, ITableRow, Nullable } from '@univerjs/core';
import {
    BooleanNumber,
    DataStreamTreeNodeType,
    DataStreamTreeTokenType,
    NumberUnitType,
    ObjectRelativeFromV,
    PositionedObjectLayoutType,
    SpacingRule,
    TableAlignmentType,
    TableRowHeightRule,
    TableSizeType,
    TableTextWrapType,
    VerticalAlignmentType,
} from '@univerjs/core';
import type {
    IDocumentSkeletonPage,
    IDocumentSkeletonRow,
    IDocumentSkeletonTable,
    IParagraphList,
} from '../../../../basics/i-document-skeleton-cached';
import type { ISectionBreakConfig } from '../../../../basics/interfaces';
import type { DocumentViewModel } from '../../view-model/document-view-model';
import type { DocumentFootnoteLayout } from '../footnote-layout';
import type { ITableRowStart as ITableRowStartState } from '../layout-map';
import type { ICellSkeletonBuildState } from '../model/page';
import type { ILayoutContext } from '../tools';
import { DocumentSkeletonPageType } from '../../../../basics/i-document-skeleton-cached';
import {
    getDocumentCompatibilityPolicy,
    isTraditionalDocumentCompatibility,
    shouldAllowImportedTableMarginOverflow,
} from '../../document-compatibility';
import { DataStreamTreeNode } from '../../view-model/data-stream-tree-node';
import { recordTableListRollback, recordTableRowLists, recordTableRowMeasure, recordTableRowStart } from '../layout-map';
import { warnLayout } from '../layout-warnings';
import {
    createNullCellPage,
    createSkeletonCellPages,
    createSkeletonPage,
    getRowBorderInset,
    getRowVerticalInset,
    getTableSliceBottomHeight,
    startSkeletonCellPagesBuild,
    stepSkeletonCellPagesBuild,
} from '../model/page';
import { resolveTableAutoFitColumns, resolveWordAutoFitColumns } from '../table-auto-fit';
import { getCellBorderWidth, getTableCellSpacing, getTableOuterBorder, hasTableCellSpacing, resolveTableCellSpacing } from '../table-cell-spacing';
import { endsPastRoom } from './paragraph/line-room';
// Body, header and footer streams can share both table IDs and character offsets.
const precomputedTableSkeletons = new WeakMap<ILayoutContext, WeakMap<DataStreamTreeNode, IDocumentSkeletonTable>>();
const precomputedSlicedTableSkeletons = new WeakMap<
    ILayoutContext,
    WeakMap<DataStreamTreeNode, { availableHeight: number; keptWithParagraph: number | 'table' | undefined; result: ISlicedTableSkeletonParams }>
>();

export interface ITableSkeletonBuildState {
    ctx: ILayoutContext;
    curPage: IDocumentSkeletonPage;
    viewModel: DocumentViewModel;
    tableNode: DataStreamTreeNode;
    sectionBreakConfig: ISectionBreakConfig;
    table: ITable;
    tableSkeleton: IDocumentSkeletonTable;
    rowIndex: number;
    rowTop: number;
    tableWidth: number;
    complete: boolean;
    currentRowNode: Nullable<DataStreamTreeNode>;
    currentRowSkeleton: Nullable<IDocumentSkeletonRow>;
    currentColumnIndex: number;
    currentRowLeft: number;
    currentRowHeight: number;
    mergedCellContentHeights: Map<string, number>;
    currentCellBuild: Nullable<ICellSkeletonBuildState>;
    /** A cell of the current row breaks the page (hasPageBreak). */
    currentRowPageBreak?: boolean;
}

export function startTableSkeletonBuild(
    ctx: ILayoutContext,
    curPage: IDocumentSkeletonPage,
    viewModel: DocumentViewModel,
    tableNode: DataStreamTreeNode,
    sectionBreakConfig: ISectionBreakConfig
): Nullable<ITableSkeletonBuildState> {
    const tableSource = viewModel.getTableByStartIndex(tableNode.startIndex)?.tableSource;
    if (tableSource == null) {
        console.warn(`Table not found when creating table skeleton at index ${tableNode.startIndex}`);
        return null;
    }
    const table = resolveTableForLayout(ctx, curPage, viewModel, tableNode, sectionBreakConfig, tableSource);

    return {
        ctx,
        curPage,
        viewModel,
        tableNode,
        sectionBreakConfig,
        table,
        tableSkeleton: getNullTableSkeleton(tableNode.startIndex, tableNode.endIndex, table),
        rowIndex: 0,
        rowTop: 0,
        tableWidth: 0,
        complete: false,
        currentRowNode: null,
        currentRowSkeleton: null,
        currentColumnIndex: 0,
        currentRowLeft: 0,
        currentRowHeight: 0,
        mergedCellContentHeights: new Map(),
        currentCellBuild: null,
    };
}

export function stepTableSkeletonBuild(state: ITableSkeletonBuildState): boolean {
    if (state.complete) {
        return true;
    }

    if (state.currentRowNode == null || state.currentRowSkeleton == null) {
        const rowNode = state.tableNode.children[state.rowIndex];
        if (rowNode != null) {
            _startUnslicedTableRow(state, rowNode);
        }
    }

    if (state.currentRowNode != null && state.currentRowSkeleton != null) {
        if (!_stepUnslicedTableRow(state)) {
            return false;
        }
    }

    if (state.rowIndex >= state.tableNode.children.length) {
        _finishTableSkeletonBuild(state);
    }

    return state.complete;
}

export function cachePrecomputedTableSkeleton(
    ctx: ILayoutContext,
    tableNode: DataStreamTreeNode,
    tableSkeleton: IDocumentSkeletonTable
): void {
    let cache = precomputedTableSkeletons.get(ctx);
    if (cache == null) {
        cache = new WeakMap();
        precomputedTableSkeletons.set(ctx, cache);
    }
    cache.set(tableNode, tableSkeleton);
}

export function createTableSkeleton(
    ctx: ILayoutContext,
    curPage: IDocumentSkeletonPage,
    viewModel: DocumentViewModel,
    tableNode: DataStreamTreeNode,
    sectionBreakConfig: ISectionBreakConfig
): Nullable<IDocumentSkeletonTable> {
    const cached = precomputedTableSkeletons.get(ctx)?.get(tableNode);
    if (cached != null) {
        return cached;
    }

    const state = startTableSkeletonBuild(ctx, curPage, viewModel, tableNode, sectionBreakConfig);
    if (state == null) {
        return null;
    }
    while (!stepTableSkeletonBuild(state)) {
        // Compatibility path remains synchronous. Incremental callers step the same state row by row.
    }

    return state.tableSkeleton;
}

function getOmittedGridWidth(table: ITable, row: number, edge: 'before' | 'after'): number {
    const count = Math.max(0, edge === 'before' ? table.tableRows[row].gridBefore ?? 0 : table.tableRows[row].gridAfter ?? 0);
    if (count === 0) {
        return 0;
    }
    const columns = edge === 'before'
        ? table.tableColumns.slice(0, count)
        : table.tableColumns.slice(Math.max(0, table.tableColumns.length - count));
    return columns.reduce((width, column) => width + column.size.width.v, 0);
}

function _startUnslicedTableRow(state: ITableSkeletonBuildState, rowNode: DataStreamTreeNode): void {
    const { table, tableSkeleton } = state;
    const { startIndex, endIndex } = rowNode;
    const row = state.rowIndex;
    if (state.curPage.type === DocumentSkeletonPageType.BODY && state.curPage.segmentId === '') {
        recordTableRowLists(state.ctx, state.tableNode.startIndex, row);
    }
    const rowSource = table.tableRows[row];
    const rowSkeleton = _getNullTableRowSkeleton(startIndex, endIndex, row, rowSource, false, tableSkeleton);
    tableSkeleton.rows.push(rowSkeleton);
    state.currentRowNode = rowNode;
    state.currentRowSkeleton = rowSkeleton;
    state.currentColumnIndex = 0;
    state.currentRowLeft = getOmittedGridWidth(table, row, 'before');
    state.currentRowHeight = 0;
    state.currentRowPageBreak = false;
}

function _stepUnslicedTableRow(state: ITableSkeletonBuildState): boolean {
    const { ctx, sectionBreakConfig, table, viewModel } = state;
    const rowNode = state.currentRowNode!;
    const rowSkeleton = state.currentRowSkeleton!;
    const row = state.rowIndex;
    const col = state.currentColumnIndex;
    const cellNode = rowNode.children[col];
    const cellConfig = table.tableRows[row].tableCells[col];

    if (cellNode != null) {
        if (isCoveredTableCell(cellConfig)) {
            const cellPageSkeleton = createMergedCoveredCellPage(
                ctx,
                sectionBreakConfig,
                table,
                row,
                col,
                rowSkeleton
            );
            const coveredRowHeight = measureCoveredRowHeight(ctx, viewModel, cellNode, sectionBreakConfig, table, row, col);
            if (coveredRowHeight > 0) {
                (cellPageSkeleton as IDocumentSkeletonPage & { coveredRowHeight?: number }).coveredRowHeight = coveredRowHeight;
            }
            _appendUnslicedCell(state, [cellPageSkeleton]);
        } else {
            state.currentCellBuild ??= startSkeletonCellPagesBuild(
                ctx,
                viewModel,
                cellNode,
                sectionBreakConfig,
                table,
                row,
                col
            );
            if (!stepSkeletonCellPagesBuild(state.currentCellBuild)) {
                return false;
            }
            const cellPageSkeletons = state.currentCellBuild.requiresSyncFallback
                ? createSkeletonCellPages(
                    ctx,
                    viewModel,
                    cellNode,
                    sectionBreakConfig,
                    table,
                    row,
                    col
                )
                : state.currentCellBuild.pages;
            state.currentCellBuild = null;
            const markRowHeight = measureMarkRowHeight(ctx, viewModel, cellNode, sectionBreakConfig, table, row, col);
            if (markRowHeight > 0) {
                (cellPageSkeletons[0] as IDocumentSkeletonPage & { coveredRowHeight?: number }).coveredRowHeight = markRowHeight;
            }
            _appendUnslicedCell(state, cellPageSkeletons);
        }
        state.currentColumnIndex++;
    }

    if (state.currentColumnIndex < rowNode.children.length) {
        return false;
    }

    _finishUnslicedTableRow(state);
    return true;
}

function _appendUnslicedCell(state: ITableSkeletonBuildState, cellPageSkeletons: IDocumentSkeletonPage[]): void {
    const rowSkeleton = state.currentRowSkeleton!;
    const row = state.rowIndex;
    const col = state.currentColumnIndex;
    const cellPageSkeleton = cellPageSkeletons[0];
    if (cellPageSkeletons.slice(1).some((page) => page.isExplicitPageBreak === true)) {
        state.tableSkeleton.hasPageBreak = true;
        state.currentRowPageBreak = true;
    }
    const pageHeight = Math.max(getCellPagesLayoutHeight(
        cellPageSkeletons,
        state.curPage.type === DocumentSkeletonPageType.CELL,
        state.viewModel,
        state.table.tableRows[row]
    ), getCoveredRowHeight(cellPageSkeleton));
    cellPageSkeleton.left = state.currentRowLeft;
    if (shouldAdvanceTableCellLeft(state.table, row, col)) {
        state.currentRowLeft += cellPageSkeleton.pageWidth;
    }
    cellPageSkeleton.parent = rowSkeleton;
    rowSkeleton.cells.push(cellPageSkeleton);
    const rowSpan = state.table.tableRows[row].tableCells[col].rowSpan ?? 1;
    if (rowSpan > 1) {
        state.mergedCellContentHeights.set(`${row}:${col}`, pageHeight);
    } else {
        state.currentRowHeight = Math.max(state.currentRowHeight, pageHeight);
    }
}

function _finishUnslicedTableRow(state: ITableSkeletonBuildState): void {
    const rowSkeleton = state.currentRowSkeleton!;
    const rowSource = state.table.tableRows[state.rowIndex];
    const { hRule, val } = rowSource.trHeight;
    let rowHeight = state.currentRowHeight;

    if (hRule === TableRowHeightRule.AT_LEAST) {
        const traditional = isTraditionalDocumentCompatibility(
            state.sectionBreakConfig.documentCompatibilityPolicy ?? getDocumentCompatibilityPolicy()
        );
        rowHeight = Math.max(rowHeight, getRowMinimumHeight(state.table, state.rowIndex, traditional));
    } else if (hRule === TableRowHeightRule.EXACT) {
        rowHeight = val.v + getSeparatedRowHeightInset(state.table, state.rowIndex);
    }
    for (const cellPageSkeleton of rowSkeleton.cells) {
        cellPageSkeleton.pageHeight = rowHeight;
    }
    _verticalAlignInCell(rowSkeleton, rowSource);

    rowSkeleton.height = rowHeight;
    rowSkeleton.top = state.rowTop;
    state.rowTop += rowHeight;
    if (state.curPage.type === DocumentSkeletonPageType.BODY && state.curPage.segmentId === '') {
        recordTableRowMeasure(state.ctx, state.tableNode.startIndex, state.rowIndex, rowHeight, state.currentRowPageBreak === true);
    }
    state.tableWidth = Math.max(state.tableWidth, state.currentRowLeft + getOmittedGridWidth(state.table, state.rowIndex, 'after'));
    state.rowIndex++;
    state.currentRowNode = null;
    state.currentRowSkeleton = null;
    state.currentColumnIndex = 0;
    state.currentCellBuild = null;
}

function _finishTableSkeletonBuild(state: ITableSkeletonBuildState): void {
    const { curPage, table, tableSkeleton } = state;
    applyMergedCellContentHeights(tableSkeleton, state.mergedCellContentHeights);
    tableSkeleton.width = state.tableWidth;
    tableSkeleton.height = tableSkeleton.rows.reduce((height, row) => {
        row.top = height;
        return height + row.height;
    }, 0);
    if (isTraditionalDocumentCompatibility(state.sectionBreakConfig.documentCompatibilityPolicy ?? getDocumentCompatibilityPolicy())) {
        resolveMergedRowHeights(tableSkeleton);
    }
    applyMergedCellSpanHeights(tableSkeleton);
    applyTableOuterBorderSpacing(tableSkeleton, state.sectionBreakConfig);

    for (const rowSkeleton of tableSkeleton.rows) {
        _verticalAlignInCell(rowSkeleton, table.tableRows[rowSkeleton.index]);
    }

    const { pageWidth, marginLeft = 0, marginRight = 0 } = curPage;
    tableSkeleton.left = getTableLeft(
        pageWidth - marginLeft - marginRight,
        tableSkeleton.width,
        table.align,
        table.indent,
        shouldAllowImportedTableMarginOverflow(state.sectionBreakConfig.documentCompatibilityPolicy ?? getDocumentCompatibilityPolicy(), table)
    );
    state.complete = true;
}

function applyMergedCellContentHeights(
    tableSkeleton: IDocumentSkeletonTable,
    mergedCellContentHeights: Map<string, number>
): void {
    for (const [cellKey, contentHeight] of mergedCellContentHeights) {
        const [rowIndex, columnIndex] = cellKey.split(':').map(Number);
        const rowSpan =
            tableSkeleton.tableSource?.tableRows[rowIndex]?.tableCells[columnIndex]?.rowSpan ?? 1;
        const spannedRows = tableSkeleton.rows.slice(rowIndex, rowIndex + rowSpan);
        const spanHeight = spannedRows.reduce((height, row) => height + row.height, 0);
        const lastRow = spannedRows[spannedRows.length - 1];

        if (lastRow != null && contentHeight > spanHeight) {
            lastRow.height += contentHeight - spanHeight;
        }
    }

    for (const rowSkeleton of tableSkeleton.rows) {
        for (const cellPageSkeleton of rowSkeleton.cells) {
            cellPageSkeleton.pageHeight = rowSkeleton.height;
        }
    }
}

function rollbackListCache(listLevel: Map<string, IParagraphList[][]>, table: DataStreamTreeNode): void {
    const { startIndex, endIndex } = table;
    for (const paragraphLists of listLevel.values()) {
        for (const paragraphList of paragraphLists) {
            if (paragraphList == null) {
                continue;
            }
            const index = paragraphList.findIndex((item) => item.paragraph.startIndex > startIndex && item.paragraph.startIndex < endIndex);
            if (index > -1) {
                paragraphList.splice(index);
            }
        }
    }
}

function getTableBorderHeight(table: ITable, firstRow: ITableRow, lastRow: ITableRow, traditional: boolean, suppressTopSpacing = false, suppressBottomSpacing = false): number {
    const firstSpacing = getTableCellSpacing(table, firstRow);
    const top = firstSpacing == null
        ? (traditional ? getRowBorderInset(firstRow, 'borderTop', true) : 0)
        : (suppressTopSpacing ? 0 : firstSpacing) + getRowBorderInset(firstRow, 'borderTop', true) * 2;
    return top + getTableSliceBottomHeight(table, lastRow, traditional, suppressBottomSpacing);
}

function getTableHorizontalBorderInset(table: ITable): number {
    return hasTableCellSpacing(table)
        ? (getCellBorderWidth(getTableOuterBorder(table, 'left')) + getCellBorderWidth(getTableOuterBorder(table, 'right'))) / 2
        : 0;
}

function getSeparatedRowHeightInset(table: ITable, row: number): number {
    const spacing = getTableCellSpacing(table, row);
    return spacing == null
        ? 0
        : spacing * 2
        + (getRowBorderInset(table.tableRows[row], 'borderTop') + getRowBorderInset(table.tableRows[row], 'borderBottom')) * 2;
}

function getRowMinimumHeight(table: ITable, index: number, traditional: boolean): number {
    const row = table.tableRows[index];
    const minimum = row.trHeight.val.v;
    if (getTableCellSpacing(table, index) == null && (!traditional || minimum <= 0)) {
        return minimum;
    }
    // Word's authored minimum excludes cell padding, borders and cell spacing;
    // content measurement already includes them, so apply them only here.
    return minimum + getRowVerticalInset(table, index, 'top') + getRowVerticalInset(table, index, 'bottom');
}

/**
 * The rows a build started from a row takes, finished, from the layout before (startTableSkeletonsBuildFromRow): their
 * place in the slice and their vertical alignment are those the layout before gave them.
 */
const finishedTableRows = new WeakSet<IDocumentSkeletonRow>();

function applyTableOuterBorderSpacing(table: IDocumentSkeletonTable, config: ISectionBreakConfig, continuation = false, continues = false): void {
    const separated = hasTableCellSpacing(table.tableSource);
    if ((!isTraditionalDocumentCompatibility(config.documentCompatibilityPolicy) && !separated) || table.rows.length === 0) {
        return;
    }
    const firstRow = table.rows[0].rowSource;
    const lastRow = table.rows[table.rows.length - 1].rowSource;
    const spacing = getTableCellSpacing(table.tableSource, firstRow);
    const traditional = isTraditionalDocumentCompatibility(config.documentCompatibilityPolicy);
    // Word omits the outer top gap on continuation pages. Repeated headers
    // retain their complete first-row spacing.
    const suppressTopSpacing = traditional && continuation && !table.rows[0].isRepeatRow;
    const top = spacing == null
        ? getRowBorderInset(firstRow, 'borderTop', true)
        : (suppressTopSpacing ? 0 : spacing) + getRowBorderInset(firstRow, 'borderTop', true) * 2;
    const left = separated ? getCellBorderWidth(getTableOuterBorder(table.tableSource, 'left')) / 2 : 0;
    for (const row of table.rows) {
        if (finishedTableRows.has(row)) {
            continue;
        }
        row.top += top;
        for (const cell of row.cells) {
            cell.left += left;
        }
    }
    table.height += getTableBorderHeight(table.tableSource, firstRow, lastRow, traditional, suppressTopSpacing, traditional && continues);
    if (separated) {
        table.width += left + getCellBorderWidth(getTableOuterBorder(table.tableSource, 'right')) / 2;
    }
}

function getCellPagesLayoutHeight(
    pages: IDocumentSkeletonPage[],
    includeContinuations: boolean,
    viewModel: DocumentViewModel,
    rowSource?: ITableRow
): number {
    const measuredPages = includeContinuations ? pages : pages.slice(0, 1);
    return measuredPages.reduce((total, page) => total + getCellPageLayoutHeight(page, viewModel, rowSource), 0);
}

function getCellPageLayoutHeight(page: IDocumentSkeletonPage, viewModel: DocumentViewModel, rowSource?: ITableRow): number {
    if (
        rowSource?.trHeight.hRule === TableRowHeightRule.AT_LEAST &&
        rowSource.trHeight.val.v > 0 &&
        isStructurallyEmptyCellPage(page, viewModel)
    ) {
        return 0;
    }

    const { marginTop = 0, marginBottom = 0 } = page;
    if (page.cellTextDirection === 'tbRlV') {
        return page.height + page.marginLeft + page.marginRight;
    }
    return page.height + marginTop + marginBottom;
}

function isStructurallyEmptyCellPage(page: IDocumentSkeletonPage, viewModel: DocumentViewModel): boolean {
    if (
        (page.skeTables?.size ?? 0) > 0 ||
        (page.skeDrawings?.size ?? 0) > 0 ||
        (page.skeColumnGroups?.size ?? 0) > 0
    ) {
        return false;
    }

    const lines = page.sections.flatMap((section) => section.columns.flatMap((column) => column.lines));
    // An authored blank paragraph with fixed/minimum leading is content, not a table terminator.
    if (lines.some((line) => {
        const style = viewModel.getParagraph(line.paragraphIndex)?.paragraphStyle;
        return (style?.spacingRule === SpacingRule.EXACT || style?.spacingRule === SpacingRule.AT_LEAST) &&
            (style.lineSpacing ?? 0) > 0;
    })) {
        return false;
    }
    const glyphs = lines.flatMap((line) =>
        line.divides.flatMap((divide) => divide.glyphGroup)
    );
    // Only one empty paragraph can be the cell terminator. Additional blank
    // paragraphs are authored vertical content, even with automatic line spacing.
    if (glyphs.length === 0 || glyphs.filter((glyph) => glyph.streamType === DataStreamTreeTokenType.PARAGRAPH).length > 1) {
        return false;
    }

    return glyphs.every(
        (glyph) =>
            glyph.streamType === DataStreamTreeTokenType.PARAGRAPH ||
            glyph.streamType === DataStreamTreeTokenType.SECTION_BREAK ||
            glyph.streamType === DataStreamTreeTokenType.DOCS_END
    );
}

export interface ISlicedTableSkeletonParams {
    skeTables: IDocumentSkeletonTable[];
    fromCurrentPage: boolean;
}

export interface ISlicedTableSkeletonBuildState {
    ctx: ILayoutContext;
    curPage: IDocumentSkeletonPage;
    viewModel: DocumentViewModel;
    tableNode: DataStreamTreeNode;
    sectionBreakConfig: ISectionBreakConfig;
    availableHeight: number;
    table: ITable;
    skeTables: IDocumentSkeletonTable[];
    createCache: ICreateTableCache;
    rowIndex: number;
    columnIndex: number;
    preparedCellPages: Map<number, IDocumentSkeletonPage[]>;
    cellPageHeights?: number[];
    /** How many times the current row was laid out again for its notes. */
    noteMeasures?: number;
    /** How many times the table was laid out again for its rows kept with the next one (getKeepNextOpening). */
    keepNextPasses?: number;
    /** The last rows kept with the paragraph after the table, as createTableSkeletons reads them (getRowsKeptWithParagraph). */
    keptWithParagraph: number | 'table' | undefined;
    /** The room the slices are laid out for: `availableHeight`, or 0 when the table starts on the next page. */
    room: number;
    /** The rows that open a page of their own (getKeepNextOpening). */
    opening: ReadonlySet<number>;
    /** The slices are laid out from the next page because the first slice held only the heading rows. */
    headingPass?: boolean;
    /** A build started from a row (startTableSkeletonsBuildFromRow): the index of the slice that row is measured in. */
    resumedSliceIndex?: number;
    /** The rows of a build started from a row measured whole, as the whole table measured them, row by row. */
    resumedRows?: Map<number, IDocumentSkeletonRow>;
    resumedPrecomputed?: { precomputed: boolean; pageBreak: boolean };
    /** The slice of the row's page holds the rows the layout before finished there, and is laid out (finishedTableRows). */
    keepsResumedSlice?: boolean;
    /** A build started from a row of the first slice decided its first slice otherwise than the layout before. */
    resumedMismatch?: boolean;
    /**
     * A build started from a row of a table with lists in its cells measures its rows whole from that row to the end
     * before its slices, as the whole measure of the table counts their items before the slices (the next row to
     * measure), then calls `afterWholeRows`.
     */
    wholeRowsAhead?: number;
    afterWholeRows?: () => void;
    /**
     * For a build that lays out the first slice of the table without measuring it whole: the height the rows measured
     * whole must pass for the table to be laid out in slices (the room of the page), checked at the end.
     */
    wholeHeightAbove?: number;
    pendingCellBuild: Nullable<ICellSkeletonBuildState>;
    complete: boolean;
    result: Nullable<ISlicedTableSkeletonParams>;
}

/**
 * How many times a row is laid out again with the page heights its notes leave. The heights only decrease, so the
 * measurement ends by itself; the bound keeps a row whose measurement does not settle from going on without end: its
 * last heights are kept, with a warning.
 */
const MAX_ROW_NOTE_MEASURES = 24;

/**
 * How many times a table is laid out again for its rows kept with the next one: each time moves the rows of one page
 * to the next, so a table with such rows at the foot of many pages takes as many layouts; the bound keeps one where
 * they do not settle from going on without end, with a warning.
 */
const MAX_KEEP_NEXT_PASSES = 32;

/** Whether this measure of a row for its notes is the last one the bound allows: it keeps its heights, with a warning. */
function isLastRowNoteMeasure(measures: number, row: number): boolean {
    if (measures < MAX_ROW_NOTE_MEASURES) {
        return false;
    }
    warnLayout(`row ${row} of a table was measured for its notes ${MAX_ROW_NOTE_MEASURES} times without settling: it keeps its last heights`);
    return true;
}

interface ICreateTableCache {
    rowTop: number;
    tableWidth: number;
    remainHeight: number;
    /**
     * Height of the page the current slice is on, when it is not the page the table started on: a table inside a
     * cell continues on the cell's following pages, whose heights differ from the first one (it is shortened by
     * the footnotes of its page, for example).
     */
    slicePageHeight?: number;
    /**
     * How many pages after the one the table started on its current slice is. A slice opened on a page where no row
     * of the table fitted is not kept, so the number of slices does not count the pages.
     */
    slicePageOffset?: number;
    /**
     * The room of the body of the page of the current slice, for a table of the body in a Word document whose page is
     * not as high as the one the table started on (getBodyPageRoom); undefined where it is.
     */
    sliceRoom?: number;
    /** A row whose first part could not stay with its notes on its page: it is laid out as opening the next page. */
    rowOpensNextPage?: number;
    /**
     * The rows that open a page of their own, in a Word document, because the rows from them to a row kept with the
     * next one would end the page without it (getKeepNextOpening).
     */
    rowsOpeningPage?: ReadonlySet<number>;
    repeatRows: DataStreamTreeNode[];
    repeatRowsHeight: number;
    notes?: ReturnType<DocumentFootnoteLayout['createTablePagination']>;
    fromCurrentPage?: boolean;
}

export function startTableSkeletonsBuild(
    ctx: ILayoutContext,
    curPage: IDocumentSkeletonPage,
    viewModel: DocumentViewModel,
    tableNode: DataStreamTreeNode,
    sectionBreakConfig: ISectionBreakConfig,
    availableHeight: number
): Nullable<ISlicedTableSkeletonBuildState> {
    const { startIndex } = tableNode;
    const tableSource = viewModel.getTableByStartIndex(startIndex)?.tableSource;
    if (tableSource == null) {
        return null;
    }
    const table = resolveTableForLayout(ctx, curPage, viewModel, tableNode, sectionBreakConfig, tableSource);
    // As createTableSkeletons: the last rows kept with the paragraph after the table go to its page.
    const keptWithParagraph = ctx.tableRowsOpeningPage?.get(startIndex);
    const state: ISlicedTableSkeletonBuildState = {
        ctx,
        curPage,
        viewModel,
        tableNode,
        sectionBreakConfig,
        availableHeight,
        table,
        skeTables: [],
        createCache: { rowTop: 0, tableWidth: 0, remainHeight: 0, repeatRows: [], repeatRowsHeight: 0 },
        rowIndex: 0,
        columnIndex: 0,
        preparedCellPages: new Map(),
        keptWithParagraph,
        room: keptWithParagraph === 'table' ? 0 : availableHeight,
        opening: new Set(typeof keptWithParagraph === 'number' ? [keptWithParagraph] : []),
        pendingCellBuild: null,
        complete: false,
        result: null,
    };
    _startTableSlices(state, state.room, state.opening);
    return state;
}

/** Lays the slices of the table out again from its first row, for `room` left on the page (the `slice` of createTableSkeletons). */
function _startTableSlices(state: ISlicedTableSkeletonBuildState, room: number, opening: ReadonlySet<number>): void {
    const { ctx, curPage, tableNode, sectionBreakConfig, table } = state;
    state.room = room;
    state.opening = opening;
    state.skeTables = [getNullTableSkeleton(tableNode.startIndex, tableNode.endIndex, table)];
    state.createCache = {
        rowTop: 0,
        tableWidth: Math.max(0, (precomputedTableSkeletons.get(ctx)?.get(tableNode)?.width ?? 0) - getTableHorizontalBorderInset(table)),
        remainHeight: room,
        rowsOpeningPage: opening,
        repeatRows: getLeadingRepeatHeaderRows(table, tableNode.children, curPage, sectionBreakConfig),
        repeatRowsHeight: 0,
        notes: ctx.footnoteLayout?.createTablePagination(curPage, sectionBreakConfig, room),
    };
    state.rowIndex = 0;
    state.columnIndex = 0;
    state.preparedCellPages = new Map();
    state.cellPageHeights = undefined;
    state.noteMeasures = 0;
    state.pendingCellBuild = null;
}

export function stepTableSkeletonsBuild(state: ISlicedTableSkeletonBuildState): boolean {
    if (state.complete) {
        return true;
    }
    if (state.wholeRowsAhead != null) {
        // the rows from the row of the start measured whole first, one a step, as the whole measure of the table does
        if (state.wholeRowsAhead < state.tableNode.children.length && state.resumedRows != null && state.resumedPrecomputed?.precomputed) {
            if (!state.resumedRows.has(state.wholeRowsAhead)) {
                state.resumedRows.set(state.wholeRowsAhead, measureWholeTableRow(state, state.wholeRowsAhead));
            }
            state.wholeRowsAhead++;
            return false;
        }
        state.wholeRowsAhead = undefined;
        state.afterWholeRows?.();
    }

    const rowNode = state.tableNode.children[state.rowIndex];
    if (rowNode == null) {
        _finishTableSkeletonsBuild(state);
        return state.complete;
    }

    const cellNode = rowNode.children[state.columnIndex];
    const rowSource = state.table.tableRows[state.rowIndex];
    const cellConfig = rowSource.tableCells[state.columnIndex];
    const traditional = isTraditionalDocumentCompatibility(state.sectionBreakConfig.documentCompatibilityPolicy ?? getDocumentCompatibilityPolicy());
    const { firstBorderHeight, minimumHeight, firstCellPageHeight, pageContentHeight, nestedCellPageHeights } = getTableRowPageHeights(
        state.ctx,
        state.curPage,
        state.skeTables,
        state.table,
        state.rowIndex,
        state.createCache,
        traditional,
        state.sectionBreakConfig
    );
    if (state.columnIndex === 0 && state.cellPageHeights == null && state.pendingCellBuild == null) {
        recordRowStart(state.ctx, state.curPage, state.tableNode, state.rowIndex, state.skeTables, state.createCache, state.room, state.resumedRows != null
            // a build from a row starts with the measure the whole build had: the rows after write it down too
            ? (state.resumedPrecomputed?.precomputed ? { hasPageBreak: state.resumedPrecomputed.pageBreak } : undefined)
            : precomputedTableSkeletons.get(state.ctx)?.get(state.tableNode));
    }
    let precomputedRow = precomputedTableSkeletons.get(state.ctx)?.get(state.tableNode)?.rows[state.rowIndex];
    if (state.resumedRows != null && state.resumedPrecomputed?.precomputed) {
        precomputedRow = state.resumedRows.get(state.rowIndex);
        if (precomputedRow == null) {
            precomputedRow = measureWholeTableRow(state, state.rowIndex);
            state.resumedRows.set(state.rowIndex, precomputedRow);
        }
    }
    // Pagination uses the same current-generation measurements as the synchronous
    // path. Only cells in rows that actually need splitting must be laid out again.
    const reusePrecomputedRow = state.cellPageHeights == null && canReusePrecomputedTableRow(state.curPage, state.createCache, rowSource, state.sectionBreakConfig, precomputedRow, firstBorderHeight, minimumHeight);
    if (!reusePrecomputedRow && cellNode != null && !isCoveredTableCell(cellConfig)) {
        state.pendingCellBuild ??= startSkeletonCellPagesBuild(
            state.ctx,
            state.viewModel,
            cellNode,
            state.sectionBreakConfig,
            state.table,
            state.rowIndex,
            state.columnIndex,
            firstCellPageHeight,
            pageContentHeight,
            joinRowPageHeights(state.cellPageHeights, nestedCellPageHeights),
            // A row of the sliced table is laid out as createTableSkeletons lays it out: with createSkeletonCellPages.
            true
        );
        if (!stepSkeletonCellPagesBuild(state.pendingCellBuild)) {
            return false;
        }
        const pages = state.pendingCellBuild.requiresSyncFallback
            ? createSkeletonCellPages(
                state.ctx,
                state.viewModel,
                cellNode,
                state.sectionBreakConfig,
                state.table,
                state.rowIndex,
                state.columnIndex,
                firstCellPageHeight,
                pageContentHeight,
                joinRowPageHeights(state.cellPageHeights, nestedCellPageHeights)
            )
            : state.pendingCellBuild.pages;
        state.pendingCellBuild = null;
        state.preparedCellPages.set(state.columnIndex, pages);
    }

    state.columnIndex++;
    if (!reusePrecomputedRow && state.columnIndex < rowNode.children.length) {
        return false;
    }

    const nextHeights = dealWithTableRow(
        state.ctx,
        state.curPage,
        state.skeTables,
        state.viewModel,
        state.sectionBreakConfig,
        rowNode,
        state.rowIndex,
        state.table,
        state.createCache,
        false,
        precomputedRow,
        state.preparedCellPages,
        state.cellPageHeights,
        isLastRowNoteMeasure(state.noteMeasures = (state.noteMeasures ?? 0) + 1, state.rowIndex)
    );
    if (nextHeights) {
        state.cellPageHeights = nextHeights;
        state.columnIndex = 0;
        state.preparedCellPages = new Map();
        return false;
    }
    state.rowIndex++;
    state.noteMeasures = 0;
    state.cellPageHeights = undefined;
    state.columnIndex = 0;
    state.preparedCellPages = new Map();
    state.pendingCellBuild = null;

    if (state.rowIndex >= state.tableNode.children.length) {
        _finishTableSkeletonsBuild(state);
    }
    return state.complete;
}

export function cachePrecomputedSlicedTableSkeletons(
    ctx: ILayoutContext,
    tableNode: DataStreamTreeNode,
    availableHeight: number,
    result: ISlicedTableSkeletonParams,
    keptWithParagraph?: number | 'table'
): void {
    let cache = precomputedSlicedTableSkeletons.get(ctx);
    if (cache == null) {
        cache = new WeakMap();
        precomputedSlicedTableSkeletons.set(ctx, cache);
    }
    cache.set(tableNode, { availableHeight, keptWithParagraph, result });
}

function _finishTableSkeletonsBuild(state: ISlicedTableSkeletonBuildState): void {
    if (state.resumedSliceIndex != null) {
        _finishResumedTableSkeletonsBuild(state);
        return;
    }
    const { curPage, availableHeight, sectionBreakConfig, table, tableNode, viewModel } = state;
    updateTableSkeletonsPosition(state.createCache, curPage, state.skeTables, table, sectionBreakConfig);
    state.skeTables.forEach((slice, index) => applyTableOuterBorderSpacing(slice, sectionBreakConfig, index > 0, index < state.skeTables.length - 1));
    // The steps of createTableSkeletons, one layout of the slices at a time.
    if (state.headingPass) {
        state.result = { skeTables: state.skeTables, fromCurrentPage: false };
        state.complete = true;
        return;
    }
    if (keepsRowsWithNext(table, curPage, sectionBreakConfig)) {
        // The rows kept with the next one that a page would end without it go to the next page, laid out again until
        // none does (getKeepNextOpening).
        const passes = state.keepNextPasses ?? 0;
        const found = getKeepNextOpening(tableNode.children, viewModel, state.skeTables, state.room === 0 || firstSliceOpensPage(state.skeTables, state.createCache, curPage, availableHeight));
        if (found !== undefined && passes >= MAX_KEEP_NEXT_PASSES) {
            warnLayout(`a table was laid out ${MAX_KEEP_NEXT_PASSES} times for its rows kept with the next one: it keeps the last layout`);
        } else if (found !== undefined) {
            state.keepNextPasses = passes + 1;
            if (found === 'table') {
                _startTableSlices(state, 0, state.opening);
            } else {
                _startTableSlices(state, state.room, new Set([...state.opening, found]));
            }
            return;
        }
    }
    // The first slice starts on this page when it fits in what is left of it, compared as a row is (endsPastRoom).
    const fromCurrentPage = state.room !== 0 && state.createCache.fromCurrentPage !== false && !endsPastRoom(state.skeTables[0].height, availableHeight);
    if (fromCurrentPage && leavesHeadingRowsAlone(table, state.skeTables, curPage, availableHeight, sectionBreakConfig)) {
        // The table starts on the next page with its heading rows: its slices are laid out again from there.
        state.headingPass = true;
        _startTableSlices(state, 0, state.opening);
        return;
    }
    state.result = {
        skeTables: state.skeTables,
        fromCurrentPage,
    };
    state.complete = true;
}

/**
 * Starts laying out the slices of a table of the body from one of its rows to its end, as createTableSkeletons gives
 * them, from the state its last pass had when it first measured that row (ITableRowStart, startLayoutFromMap); step
 * it with stepTableSkeletonsBuild. The slices before that row are not laid out: what the row's measure reads of them
 * (the index of the current slice, its first row, its number of rows and height) stands in a slice without content,
 * dropped at the end with the slices before it. `curPage` is the page the table starts on, `rowPage` the page the row
 * is first measured on, whose notes hold nothing of the rows before it.
 */
export function startTableSkeletonsBuildFromRow(
    ctx: ILayoutContext,
    curPage: IDocumentSkeletonPage,
    viewModel: DocumentViewModel,
    tableNode: DataStreamTreeNode,
    sectionBreakConfig: ISectionBreakConfig,
    start: Omit<ITableRowStartState, 'opening' | 'keptWithParagraph'>,
    rowPage: IDocumentSkeletonPage,
    sliceRows?: IDocumentSkeletonRow[]
): Nullable<ISlicedTableSkeletonBuildState> {
    const { startIndex, endIndex, children: rowNodes } = tableNode;
    const tableSource = viewModel.getTableByStartIndex(startIndex)?.tableSource;
    if (tableSource == null || start.row >= rowNodes.length || (sliceRows != null && sliceRows.length !== start.sliceRows)) {
        return null;
    }
    const table = resolveTableForLayout(ctx, curPage, viewModel, tableNode, sectionBreakConfig, tableSource);
    const skeTables: IDocumentSkeletonTable[] = [];
    for (let index = 0; index <= start.sliceIndex; index++) {
        skeTables.push(getNullTableSkeleton(startIndex, endIndex, table));
    }
    const current = skeTables[skeTables.length - 1];
    if (sliceRows != null) {
        // the rows of the slice before the row, as the layout before finished them: the slice is laid out from them
        for (const row of sliceRows) {
            finishedTableRows.add(row);
            row.parent = current;
            current.rows.push(row);
        }
    } else if (start.sliceFirstRow != null && start.sliceRows > 0) {
        for (let index = 0; index < start.sliceRows; index++) {
            const stand = _getNullTableRowSkeleton(startIndex, endIndex, start.sliceFirstRow, table.tableRows[start.sliceFirstRow], false, current);
            stand.height = index === 0 ? start.sliceHeight : 0;
            current.rows.push(stand);
        }
    }
    current.height = start.sliceHeight;
    const contentHeight = rowPage.pageHeight - rowPage.marginTop - rowPage.marginBottom;
    return {
        ctx,
        curPage,
        viewModel,
        tableNode,
        sectionBreakConfig,
        availableHeight: start.room,
        table,
        skeTables,
        createCache: {
            rowTop: start.rowTop,
            tableWidth: start.tableWidth,
            remainHeight: start.remainHeight,
            slicePageHeight: start.slicePageHeight,
            slicePageOffset: start.slicePageOffset,
            sliceRoom: start.sliceRoom,
            rowOpensNextPage: start.rowOpensNextPage,
            repeatRows: getLeadingRepeatHeaderRows(table, rowNodes, curPage, sectionBreakConfig),
            repeatRowsHeight: start.repeatRowsHeight,
            fromCurrentPage: start.fromCurrentPage,
            // the notes of the page of the row, as the table's pagination has them there: from the room the table
            // started with on its first page, from the top on the pages after it
            notes: ctx.footnoteLayout?.createTablePagination(rowPage, sectionBreakConfig, start.sliceIndex === 0 ? start.room : contentHeight),
        },
        rowIndex: start.row,
        columnIndex: 0,
        preparedCellPages: new Map(),
        keptWithParagraph: undefined,
        room: start.room,
        opening: new Set(),
        pendingCellBuild: null,
        complete: false,
        result: null,
        resumedSliceIndex: start.sliceIndex,
        resumedRows: new Map(),
        resumedPrecomputed: { precomputed: start.precomputed, pageBreak: start.precomputedPageBreak },
        keepsResumedSlice: sliceRows != null,
    };
}

/**
 * A row of a table measured whole, as the whole table measures it (createTableSkeleton): its cells at the height
 * they take, its height and vertical alignment, and the place the outer borders give it.
 */
function measureWholeTableRow(state: ISlicedTableSkeletonBuildState, row: number): IDocumentSkeletonRow {
    const { ctx, curPage, viewModel, tableNode, sectionBreakConfig, table } = state;
    const whole: ITableSkeletonBuildState = {
        ctx,
        curPage,
        viewModel,
        tableNode,
        sectionBreakConfig,
        table,
        tableSkeleton: getNullTableSkeleton(tableNode.startIndex, tableNode.endIndex, table),
        rowIndex: row,
        rowTop: 0,
        tableWidth: 0,
        complete: false,
        currentRowNode: null,
        currentRowSkeleton: null,
        currentColumnIndex: 0,
        currentRowLeft: 0,
        currentRowHeight: 0,
        mergedCellContentHeights: new Map(),
        currentCellBuild: null,
    };
    _startUnslicedTableRow(whole, tableNode.children[row]);
    while (!_stepUnslicedTableRow(whole)) {
        // one cell a step, as the whole table
    }
    const rowSkeleton = whole.tableSkeleton.rows[0];
    _verticalAlignInCell(rowSkeleton, table.tableRows[row]);
    // the outer borders of the whole table, from its first row
    const first = _getNullTableRowSkeleton(tableNode.startIndex, tableNode.endIndex, 0, table.tableRows[0], false, whole.tableSkeleton);
    const outer = { ...whole.tableSkeleton, rows: row === 0 ? [rowSkeleton] : [first, rowSkeleton] };
    applyTableOuterBorderSpacing(outer, sectionBreakConfig);
    whole.tableSkeleton.hasPageBreak = state.resumedPrecomputed?.pageBreak === true;
    rowSkeleton.parent = whole.tableSkeleton;
    return rowSkeleton;
}

/** Whether a row is one the layout before finished (startTableSkeletonsBuildFromRow), and marks a copy of it as one. */
export function isFinishedTableRow(row: IDocumentSkeletonRow): boolean {
    return finishedTableRows.has(row);
}

export function markFinishedTableRow(row: IDocumentSkeletonRow): void {
    finishedTableRows.add(row);
}

/** The first slice a build started from a row lays out (the slice of the row's page, or the one after it). */
export function getResumedTableFirstSlice(state: ISlicedTableSkeletonBuildState): number {
    return state.resumedSliceIndex! + (state.keepsResumedSlice ? 0 : 1);
}

/**
 * Copies of the slices a build started from a row has laid out so far (`slices`, from getResumedTableFirstSlice),
 * finished as its end finishes them, for a publication before it ends: the last of them is still laid out, the others
 * are complete. False when the first slice would be decided otherwise than the layout before decided it.
 */
export function finishResumedTableSlicesPreview(state: ISlicedTableSkeletonBuildState, slices: IDocumentSkeletonTable[]): boolean {
    const first = getResumedTableFirstSlice(state);
    updateTableSkeletonsPosition(state.createCache, state.curPage, slices, state.table, state.sectionBreakConfig);
    slices.forEach((slice, index) => {
        slice.tableId = getTableSliceId(state.table.tableId, first + index);
        applyTableOuterBorderSpacing(slice, state.sectionBreakConfig, first + index > 0, index < slices.length - 1);
    });
    if (first > 0) {
        return true;
    }
    const fromCurrentPage = state.room !== 0 && state.createCache.fromCurrentPage !== false && slices.length > 1 &&
        !endsPastRoom(slices[0].height, state.availableHeight);
    return fromCurrentPage && !leavesHeadingRowsAlone(state.table, slices, state.curPage, state.availableHeight, state.sectionBreakConfig);
}

/**
 * The end of a build started from a row: its slices from the one after the row's page, or from the row's page when
 * the build started from the rows the layout before finished on it (keepsResumedSlice).
 */
function _finishResumedTableSkeletonsBuild(state: ISlicedTableSkeletonBuildState): void {
    const first = state.resumedSliceIndex! + (state.keepsResumedSlice ? 0 : 1);
    const laid = state.skeTables.slice(first);
    if (laid.length > 0) {
        updateTableSkeletonsPosition(state.createCache, state.curPage, laid, state.table, state.sectionBreakConfig);
        laid.forEach((slice, index) => {
            slice.tableId = first + index === 0 && state.skeTables.length === 1 ? state.table.tableId : getTableSliceId(state.table.tableId, first + index);
            applyTableOuterBorderSpacing(slice, state.sectionBreakConfig, first + index > 0, index < laid.length - 1);
        });
    }
    if (first === 0) {
        // The first slice, on the page of the table: as createTableSkeletons decides it, on that page when it fits what
        // is left of it, and not with its heading rows alone. A build that would decide otherwise does not hold.
        const fromCurrentPage = state.room !== 0 && state.createCache.fromCurrentPage !== false && laid.length > 0 &&
            !endsPastRoom(laid[0].height, state.availableHeight);
        state.resumedMismatch = !fromCurrentPage || leavesHeadingRowsAlone(state.table, laid, state.curPage, state.availableHeight, state.sectionBreakConfig);
    }
    state.result = { skeTables: laid, fromCurrentPage: false };
    state.complete = true;
}

/** Writes down the state of the slices of a table of the body when a row is first measured (layout-map.ts). */
function recordRowStart(
    ctx: ILayoutContext,
    curPage: IDocumentSkeletonPage,
    tableNode: DataStreamTreeNode,
    row: number,
    skeTables: IDocumentSkeletonTable[],
    cache: ICreateTableCache,
    room: number,
    precomputedTable: Pick<IDocumentSkeletonTable, 'hasPageBreak'> | undefined
): void {
    if (ctx.bodyBlockStates == null || curPage.type !== DocumentSkeletonPageType.BODY || curPage.segmentId !== '') {
        return;
    }
    const slice = getCurTableSkeleton(skeTables);
    recordTableRowStart(ctx, tableNode.startIndex, {
        row,
        room,
        rowTop: cache.rowTop,
        tableWidth: cache.tableWidth,
        remainHeight: cache.remainHeight,
        slicePageHeight: cache.slicePageHeight,
        slicePageOffset: cache.slicePageOffset,
        sliceRoom: cache.sliceRoom,
        rowOpensNextPage: cache.rowOpensNextPage,
        repeatRowsHeight: cache.repeatRowsHeight,
        fromCurrentPage: cache.fromCurrentPage,
        sliceIndex: skeTables.length - 1,
        sliceFirstRow: slice.rows[0]?.index ?? null,
        sliceRows: slice.rows.length,
        sliceHeight: slice.height,
        precomputed: precomputedTable != null,
        precomputedPageBreak: precomputedTable?.hasPageBreak === true,
        opening: cache.rowsOpeningPage?.size ?? 0,
        keptWithParagraph: ctx.tableRowsOpeningPage?.has(tableNode.startIndex) === true,
    });
}

// Create skeletons of a table, which may be divided into different pages according to the available height of the page.
export function createTableSkeletons(
    ctx: ILayoutContext,
    curPage: IDocumentSkeletonPage,
    viewModel: DocumentViewModel,
    tableNode: DataStreamTreeNode,
    sectionBreakConfig: ISectionBreakConfig,
    availableHeight: number
): ISlicedTableSkeletonParams {
    const skeTables: IDocumentSkeletonTable[] = [];
    const { startIndex, endIndex, children: rowNodes } = tableNode;
    // the last rows kept with the paragraph after the table that go to its page (getRowsKeptWithParagraph)
    const keptWithParagraph = ctx.tableRowsOpeningPage?.get(startIndex);
    const precomputedSliced = precomputedSlicedTableSkeletons.get(ctx)?.get(tableNode);
    if (
        precomputedSliced != null &&
        // Laid out by the incremental layout for the same room and the same rows kept with the paragraph after it.
        precomputedSliced.keptWithParagraph === keptWithParagraph &&
        Math.abs(precomputedSliced.availableHeight - availableHeight) < 0.01
    ) {
        precomputedSlicedTableSkeletons.get(ctx)?.delete(tableNode);
        precomputedTableSkeletons.get(ctx)?.delete(tableNode);
        return precomputedSliced.result;
    }

    if (
        ctx.deferSlicedTableLayout?.({
            curPage,
            viewModel,
            tableNode,
            sectionBreakConfig,
            availableHeight,
        }) === true
    ) {
        // The current paragraph attempt is transactional and will be discarded.
        // Returning an empty split lets the existing layout stack unwind without
        // publishing provisional geometry; the incremental coordinator restores
        // the paragraph checkpoint after the deferred calculation completes.
        return { skeTables: [], fromCurrentPage: false };
    }

    const tableSource = viewModel.getTableByStartIndex(startIndex)?.tableSource;
    if (tableSource == null) {
        console.warn(`Table not found when creating sliced table skeletons at index ${startIndex}`);
        return {
            skeTables,
            fromCurrentPage: false,
        };
    }
    const table = resolveTableForLayout(ctx, curPage, viewModel, tableNode, sectionBreakConfig, tableSource);

    const repeatRows = getLeadingRepeatHeaderRows(table, rowNodes, curPage, sectionBreakConfig);
    const precomputedTable = precomputedTableSkeletons.get(ctx)?.get(tableNode);
    precomputedTableSkeletons.get(ctx)?.delete(tableNode);

    // The slices of the table for the room left on this page: none at all lays the table out from the next page. The
    // rows of `opening` open a page of their own for the rows kept with the next one (getKeepNextOpening).
    const slice = (room: number, opening?: ReadonlySet<number>) => {
        const slices = [getNullTableSkeleton(startIndex, endIndex, table)];
        const createCache: ICreateTableCache = {
            rowTop: 0,
            tableWidth: Math.max(0, (precomputedTable?.width ?? 0) - getTableHorizontalBorderInset(table)),
            remainHeight: room,
            rowsOpeningPage: opening,
            repeatRows,
            repeatRowsHeight: 0,
            notes: ctx.footnoteLayout?.createTablePagination(curPage, sectionBreakConfig, room),
        };

        for (const rowNode of rowNodes) {
            const row = rowNodes.indexOf(rowNode);

            let cellPageHeights: number[] | undefined;
            let measures = 0;
            recordRowStart(ctx, curPage, tableNode, row, slices, createCache, room, precomputedTable);
            do {
                cellPageHeights = dealWithTableRow(
                    ctx,
                    curPage,
                    slices,
                    viewModel,
                    sectionBreakConfig,
                    rowNode,
                    row,
                    table,
                    createCache,
                    false,
                    precomputedTable?.rows[row],
                    undefined,
                    cellPageHeights,
                    isLastRowNoteMeasure(++measures, row)
                );
            } while (cellPageHeights);
        }

        updateTableSkeletonsPosition(createCache, curPage, slices, table, sectionBreakConfig);
        slices.forEach((table, index) => applyTableOuterBorderSpacing(table, sectionBreakConfig, index > 0, index < slices.length - 1));
        return { slices, createCache };
    };

    let room = keptWithParagraph === 'table' ? 0 : availableHeight;
    let opening: ReadonlySet<number> = new Set(typeof keptWithParagraph === 'number' ? [keptWithParagraph] : []);
    let { slices, createCache } = slice(room, opening);
    // The rows kept with the next one that a page would end without it go to the next page, laid out again until none
    // does (getKeepNextOpening).
    for (let passes = 0; keepsRowsWithNext(table, curPage, sectionBreakConfig); passes++) {
        const found = getKeepNextOpening(rowNodes, viewModel, slices, room === 0 || firstSliceOpensPage(slices, createCache, curPage, availableHeight));
        if (found === undefined) {
            break;
        }
        if (passes >= MAX_KEEP_NEXT_PASSES) {
            warnLayout(`a table was laid out ${MAX_KEEP_NEXT_PASSES} times for its rows kept with the next one: it keeps the last layout`);
            break;
        }
        if (found === 'table') {
            room = 0;
        } else {
            opening = new Set([...opening, found]);
        }
        ({ slices, createCache } = slice(room, opening));
    }
    // The first slice starts on this page when it fits in what is left of it, compared as a row is (endsPastRoom):
    // Univer kept on the page a first slice of a Word document up to 12 px past it (currentPageOverflowTolerance).
    const fromCurrentPage = room !== 0 && createCache.fromCurrentPage !== false && !endsPastRoom(slices[0].height, availableHeight);
    if (fromCurrentPage && leavesHeadingRowsAlone(table, slices, curPage, availableHeight, sectionBreakConfig)) {
        return {
            skeTables: slice(0, opening).slices,
            fromCurrentPage: false,
        };
    }

    return {
        skeTables: slices,
        fromCurrentPage,
    };
}

/**
 * Whether the first slice of a table of a Word document would hold nothing but the heading rows the table starts with
 * (w:tblHeader): Word keeps them with the row after them, and starts the table on the next page, its heading rows
 * with it (the verifier's probe v8-intestazione-58: the heading row of a table inside a cell, with a note, stayed alone
 * at the foot of page 1, and Word puts it at the top of page 2). So with any number of heading rows, and whatever the
 * row after them: one that can split keeps them on this page with a line of it, one that cannot only whole. A table
 * that opens its page stays there, as it would on the next one, and so does a table in a frame of its own (floating),
 * which no case decides.
 */
function leavesHeadingRowsAlone(
    table: ITable,
    slices: IDocumentSkeletonTable[],
    curPage: IDocumentSkeletonPage,
    availableHeight: number,
    sectionBreakConfig: ISectionBreakConfig
): boolean {
    if (slices.length < 2 || table.textWrap === TableTextWrapType.WRAP ||
        !isTraditionalDocumentCompatibility(sectionBreakConfig.documentCompatibilityPolicy ?? getDocumentCompatibilityPolicy())) {
        return false;
    }
    let headings = 0;
    while (table.tableRows[headings]?.repeatHeaderRow === BooleanNumber.TRUE) {
        headings++;
    }
    const rows = slices[0].rows;
    if (headings === 0 || rows.length === 0 || rows.some((row) => row.isRepeatRow || row.index >= headings)) {
        return false;
    }
    // A table that opens its page (or its cell's page) has the whole room of it.
    return availableHeight < curPage.pageHeight - curPage.marginTop - curPage.marginBottom - 1;
}

/**
 * Whether a row of a table of a Word document is kept with the row after it: the first paragraph of its first cell
 * keeps with the next (w:keepNext). Word 365, probes righe-keepnext and righe-keepnext2 of the bench: the row goes to
 * the next page with the row after it when that paragraph has keepNext (K1, K2 with the first of two cells, K4 with
 * the first of two paragraphs), and stays when only another paragraph or another cell has it (K5, K10, K11).
 */
function rowKeepsWithNext(viewModel: DocumentViewModel, rowNode: DataStreamTreeNode | undefined): boolean {
    const paragraph = rowNode?.children[0]?.children[0]?.children[0];
    return paragraph?.nodeType === DataStreamTreeNodeType.PARAGRAPH &&
        viewModel.getParagraph(paragraph.endIndex)?.paragraphStyle?.keepNext === BooleanNumber.TRUE;
}

/**
 * Where the slices of a table of the body of a Word document leave a row kept with the next one (rowKeepsWithNext)
 * at the foot of a page, its first part or the whole of it, without the row after it: the first of the rows kept with
 * each other up to it, which goes with them to the next page (Word 365, probes righe-keepnext of the bench: K1 one row,
 * K6 three rows, K9 a row of three lines that would split goes whole). Rows kept with each other from the top of
 * their page stay as they are (K8, a table of 70 such rows, breaks where it would without them), and so do those
 * from the first row of a table that starts at the top of its page; from the first row of a table that does not,
 * 'table': the table starts on the next page. The last row of a table keeps with the paragraph after it (K12,
 * getRowsKeptWithParagraph). Undefined where no row goes to the next page.
 */
function getKeepNextOpening(
    rowNodes: DataStreamTreeNode[],
    viewModel: DocumentViewModel,
    slices: IDocumentSkeletonTable[],
    opensPage: boolean
): number | 'table' | undefined {
    // the slice each row starts on
    const starts = new Map<number, number>();
    slices.forEach((slice, index) => slice.rows.forEach((row) => {
        if (!row.isRepeatRow && !starts.has(row.index)) {
            starts.set(row.index, index);
        }
    }));
    for (let index = 0; index + 1 < slices.length; index++) {
        const rows = slices[index].rows.filter((row) => !row.isRepeatRow);
        if (rows.length === 0) {
            continue;
        }
        const last = rows[rows.length - 1].index;
        if (last >= rowNodes.length - 1 || starts.get(last) !== index || !rowKeepsWithNext(viewModel, rowNodes[last])) {
            continue;
        }
        let first = last;
        while (first > rows[0].index && starts.get(first - 1) === index && rowKeepsWithNext(viewModel, rowNodes[first - 1])) {
            first--;
        }
        if (first > rows[0].index) {
            return first;
        }
        if (index === 0 && !opensPage) {
            return 'table';
        }
    }
    return undefined;
}

/**
 * Word keeps the last row of a table with the paragraph after the table when that row keeps with the next one
 * (rowKeepsWithNext): where the paragraph starts on a later page than the one the last row starts on, the last row
 * goes to the paragraph's page, with the rows kept with each other up to it, or the whole table when they are all its
 * rows and it does not open its page (Word 365, probe righe-keepnext2 of the bench, K12: a table of two rows whose last
 * one keeps with the next, at the foot of a page with no room for the paragraph after it; the last row goes to the
 * next page). Rows kept with each other from the top of their page stay, as getKeepNextOpening's. Undefined where
 * nothing moves.
 */
export function getRowsKeptWithParagraph(
    rowNodes: DataStreamTreeNode[],
    viewModel: DocumentViewModel,
    slices: IDocumentSkeletonTable[],
    paragraphPage: IDocumentSkeletonPage,
    opensPage: boolean
): number | 'table' | undefined {
    const last = rowNodes.length - 1;
    if (last < 0 || !rowKeepsWithNext(viewModel, rowNodes[last])) {
        return undefined;
    }
    const index = slices.findIndex((slice) => slice.rows.some((row) => !row.isRepeatRow && row.index === last));
    if (index < 0 || slices[index].parent == null || slices[index].parent === paragraphPage) {
        return undefined;
    }
    const rows = slices[index].rows.filter((row) => !row.isRepeatRow);
    let first = last;
    while (first > rows[0].index && rowKeepsWithNext(viewModel, rowNodes[first - 1])) {
        first--;
    }
    if (first > rows[0].index) {
        return first;
    }
    return index === 0 && !opensPage ? 'table' : undefined;
}

function updateTableSkeletonsPosition(
    cache: ICreateTableCache,
    curPage: IDocumentSkeletonPage,
    skeTables: IDocumentSkeletonTable[],
    table: ITable,
    sectionBreakConfig: ISectionBreakConfig
) {
    const { pageWidth, marginLeft = 0, marginRight = 0 } = curPage;
    const { tableWidth } = cache;
    const tableLeft = getTableLeft(
        pageWidth - marginLeft - marginRight,
        tableWidth + getTableHorizontalBorderInset(table),
        table.align,
        table.indent,
        shouldAllowImportedTableMarginOverflow(sectionBreakConfig.documentCompatibilityPolicy ?? getDocumentCompatibilityPolicy(), table)
    );
    const rowFragments = new Map<number, number>();
    for (const part of skeTables) {
        for (const row of part.rows) {
            if (!row.isRepeatRow) {
                rowFragments.set(row.index, (rowFragments.get(row.index) ?? 0) + 1);
            }
        }
    }

    let tableIndex = 0;
    for (const tableSkeleton of skeTables) {
        applyMergedCellSpanHeights(tableSkeleton);
        // Pagination restores the visible merged height after aligning each row.
        // Re-align only merged masters; actual split-row content stays top-aligned.
        for (const row of tableSkeleton.rows) {
            if (!finishedTableRows.has(row)) {
                _verticalAlignInCell(row, table.tableRows[row.index], (rowFragments.get(row.index) ?? 0) > 1, true);
            }
        }

        // Update table width and left.
        tableSkeleton.width = tableWidth;
        tableSkeleton.left = tableLeft;

        // Reset table st and ed.
        tableSkeleton.st = tableSkeleton.rows[0].st - 1;
        tableSkeleton.ed = tableSkeleton.rows[tableSkeleton.rows.length - 1].ed + 1;

        // Reset table id.
        if (skeTables.length > 1) {
            tableSkeleton.tableId = getTableSliceId(table.tableId, tableIndex);
            tableIndex++;
        }
    }
}

function getCurTableSkeleton(skeTables: IDocumentSkeletonTable[]): IDocumentSkeletonTable {
    return skeTables[skeTables.length - 1];
}

function getAvailableHeight(curPage: IDocumentSkeletonPage, cache: ICreateTableCache, hasRepeatHeader: boolean) {
    const { marginTop, marginBottom } = curPage;
    const pageHeight = cache.slicePageHeight ?? curPage.pageHeight;
    let pageContentHeight = cache.sliceRoom ?? pageHeight - marginTop - marginBottom;

    if (hasRepeatHeader) {
        pageContentHeight -= cache.repeatRowsHeight;
    }

    return pageContentHeight;
}

/**
 * The height of the page a row that cannot split goes on whole: the current one or, when it does not fit what is left
 * of it, the next. A table inside a cell starts on the cell's page, which can be much shorter than the pages after it
 * (the rest of a page at its foot): a row that cannot split, measured against it, took one line of each page and left
 * the rest of five pages empty (the verifier's probe v8-doppia-60, B2 of the seventh and eighth checks). Documents that
 * are not Word keep the height of the current page.
 */
function getWholeRowAvailableHeight(
    curPage: IDocumentSkeletonPage,
    cache: ICreateTableCache,
    sectionBreakConfig: ISectionBreakConfig,
    hasRepeatHeader: boolean
): number {
    const current = getAvailableHeight(curPage, cache, hasRepeatHeader);
    if (curPage.type !== DocumentSkeletonPageType.CELL ||
        !isTraditionalDocumentCompatibility(sectionBreakConfig.documentCompatibilityPolicy ?? getDocumentCompatibilityPolicy())) {
        return current;
    }
    const slicePageHeight = getContinuationPageHeight(curPage, sectionBreakConfig, (cache.slicePageOffset ?? 0) + 1);
    return Math.max(current, getAvailableHeight(curPage, { ...cache, slicePageHeight }, hasRepeatHeader));
}

/**
 * The heights of the pages of the cells of a row of a table inside a cell, in a Word document: the first one that
 * left for the row, the next ones those of the cell's following pages that the row holding the cell measured for
 * them (sectionBreakConfig.cellPageHeights: the body left by the notes of each page), not the full height of a page.
 * Only the table of the body measures its rows against their notes page by page: a table inside it filled every page
 * of its cells to the full height, and the notes of its rows went to the page after their references (the verifier's
 * probe v8-doppia-60, B2 of the seventh and eighth checks). Undefined where the cell has no such heights.
 */
function getNestedCellPageHeights(
    curPage: IDocumentSkeletonPage,
    cache: ICreateTableCache,
    sectionBreakConfig: ISectionBreakConfig,
    firstCellPageHeight: number,
    nextBorderHeight: number,
    hasRepeatHeader: boolean
): number[] | undefined {
    const enclosing = sectionBreakConfig.cellPageHeights;
    if (curPage.type !== DocumentSkeletonPageType.CELL || !enclosing?.length) {
        return undefined;
    }
    const offset = cache.slicePageOffset ?? 0;
    const following = enclosing.length - ((curPage.pageNumber ?? 1) + offset);
    if (following <= 0) {
        return undefined;
    }
    const heights = [firstCellPageHeight];
    for (let page = 1; page <= following; page++) {
        const slicePageHeight = getContinuationPageHeight(curPage, sectionBreakConfig, offset + page);
        heights.push(getAvailableHeight(curPage, { ...cache, slicePageHeight }, hasRepeatHeader) - nextBorderHeight);
    }
    return heights;
}

const bodyPageRooms = new WeakMap<ILayoutContext, Map<string, number>>();

/**
 * The room of the body of the page `offset` pages after the one a table of the body started on: the height of the page
 * less its margins, as its header and footer push them (a section with a first page of its own, or with even and odd
 * pages). The page is laid out as the section lays it out (createSkeletonPage), without being kept.
 */
function getBodyPageRoom(ctx: ILayoutContext, curPage: IDocumentSkeletonPage, sectionBreakConfig: ISectionBreakConfig, offset: number): number {
    if (ctx.skeletonResourceReference == null) {
        // A table laid out on its own, out of a document, has the room of the page it is on.
        return curPage.pageHeight - curPage.marginTop - curPage.marginBottom;
    }
    let rooms = bodyPageRooms.get(ctx);
    if (rooms == null) {
        rooms = new Map();
        bodyPageRooms.set(ctx, rooms);
    }
    const pageNumber = (curPage.pageNumber ?? 1) + offset;
    const key = `${sectionBreakConfig.sectionId ?? ''}|${pageNumber}`;
    let room = rooms.get(key);
    if (room == null) {
        // A page laid out only to read its room is not a page of the document: it does not record its stories.
        const creations = ctx.storyPageCreations;
        ctx.storyPageCreations = undefined;
        try {
            const page = createSkeletonPage(ctx, sectionBreakConfig, ctx.skeletonResourceReference, pageNumber);
            room = page.pageHeight - page.marginTop - page.marginBottom;
        } finally {
            ctx.storyPageCreations = creations;
        }
        rooms.set(key, room);
    }
    return room;
}

/** How many pages after its first the parts of a row of a table of the body take their heights for (getBodyCellPageHeights). */
const BODY_CELL_PAGES = 256;

/**
 * The heights of the pages of the cells of a row of a table of the body, in a Word document whose pages after the
 * current one are not as high as it: the first what is left for the row, the next ones the room of their own page
 * (getBodyPageRoom; after the first of them the pages alternate, even and odd), less the header rows the table repeats
 * and the borders a later part adds. A row that went on to lower pages kept the height of the page it started on and
 * its parts went past the body (the verifier's probes v15-b2-prima-bassa and v15-b2-pari-dispari, B2M of the fifteenth
 * check); on higher pages they held less than Word puts there. Undefined where the pages are as high as this one.
 */
function getBodyCellPageHeights(
    ctx: ILayoutContext,
    curPage: IDocumentSkeletonPage,
    cache: ICreateTableCache,
    sectionBreakConfig: ISectionBreakConfig,
    firstCellPageHeight: number,
    nextBorderHeight: number,
    hasRepeatHeader: boolean
): number[] | undefined {
    if (curPage.type === DocumentSkeletonPageType.CELL) {
        return undefined;
    }
    const offset = cache.slicePageOffset ?? 0;
    const repeat = hasRepeatHeader ? cache.repeatRowsHeight : 0;
    const current = getAvailableHeight(curPage, cache, hasRepeatHeader);
    const rooms = [getBodyPageRoom(ctx, curPage, sectionBreakConfig, offset + 1), getBodyPageRoom(ctx, curPage, sectionBreakConfig, offset + 2)]
        .map((room) => room - repeat);
    if (rooms.every((room) => Math.abs(room - current) < 1e-6)) {
        return undefined;
    }
    const heights = [firstCellPageHeight];
    for (let page = 1; page <= BODY_CELL_PAGES; page++) {
        heights.push(rooms[(page - 1) % 2] - nextBorderHeight);
    }
    return heights;
}

/**
 * The heights of the pages of a row's cells: those its notes left (measured, up to the last page they made lower;
 * measureRow) and after them the heights of the pages without notes (getNestedCellPageHeights, getBodyCellPageHeights).
 * A row of the body whose notes made a page lower took the height of its first page for every page after it: on pages
 * higher than the first its cells held less than Word puts there, and a table inside them less on each page (the
 * verifier's probe v16-quadrupla-prima-alta-50, QN of the sixteenth check).
 */
function joinRowPageHeights(measured: readonly number[] | undefined, pages: readonly number[] | undefined): readonly number[] | undefined {
    if (measured == null || pages == null || pages.length <= measured.length) {
        return measured ?? pages;
    }
    return [...measured, ...pages.slice(measured.length)];
}

/**
 * The room of the pages of a row's cells after the first, those it has no heights of its own for. For a table of the
 * body, or a document that is not Word, the room of the page it is on. A table inside a cell in a Word document goes on
 * on the cell's later pages, which are as high as its page size says (the pages after those the cell has heights for):
 * the cell's page it is on is the rest of a page when the cell's table started low on it. With three tables inside each
 * other, a row whose cell held the innermost one took that rest for each of its pages: six rows on each page from the
 * third, and the rest of the page empty (the verifier's probe v16-quadrupla-prima-alta-50, QN of the sixteenth check).
 * The room never gets lower than the page's: the cell's later pages are not lower than the page it is on.
 */
function getFollowingCellPagesHeight(
    curPage: IDocumentSkeletonPage,
    cache: ICreateTableCache,
    sectionBreakConfig: ISectionBreakConfig,
    traditional: boolean,
    hasRepeatHeader: boolean
): number {
    const current = getAvailableHeight(curPage, cache, hasRepeatHeader);
    const slicePageHeight = sectionBreakConfig.pageSize?.height;
    if (!traditional || curPage.type !== DocumentSkeletonPageType.CELL || slicePageHeight == null || !Number.isFinite(slicePageHeight)) {
        return current;
    }
    return Math.max(current, getAvailableHeight(curPage, { ...cache, slicePageHeight }, hasRepeatHeader));
}

interface ITableRowPageHeights {
    /** The row does not fit in what is left of the page and starts the next one. */
    opensNewPage: boolean;
    firstBorderHeight: number;
    /** The height the outer borders add to a slice of the row alone, on a page after the first. */
    nextBorderHeight: number;
    minimumHeight: number;
    firstCellPageHeight: number;
    pageContentHeight: number;
    availableHeight: number;
    canRowSplit: boolean;
    suppressContinuationTopSpacing: boolean;
    /** The heights of the pages of the row's cells inside a cell (getNestedCellPageHeights). */
    nestedCellPageHeights?: number[];
}

function getTableRowPageHeights(
    ctx: ILayoutContext,
    curPage: IDocumentSkeletonPage,
    skeTables: IDocumentSkeletonTable[],
    table: ITable,
    row: number,
    cache: ICreateTableCache,
    traditional: boolean,
    sectionBreakConfig: ISectionBreakConfig,
    isRepeatRow = false
): ITableRowPageHeights {
    const rowSource = table.tableRows[row];
    const currentTable = getCurTableSkeleton(skeTables);
    const firstRowSource = currentTable.rows[0]?.rowSource ?? rowSource;
    const suppressContinuationTopSpacing = traditional && cache.repeatRows.length === 0;
    const canRowSplit = rowSource.cantSplit !== BooleanNumber.TRUE && rowSource.trHeight.hRule !== TableRowHeightRule.EXACT;
    const hasFollowingRows = row < table.tableRows.length - 1;
    // Trial split rows can use the bottom gap that disappears at a page break.
    // Whole final rows still reserve the complete frame when they are appended.
    const firstBorderHeight = getTableBorderHeight(table, firstRowSource, rowSource, traditional, suppressContinuationTopSpacing && skeTables.length > 1, traditional && (canRowSplit || hasFollowingRows));
    const nextBorderHeight = getTableBorderHeight(table, rowSource, rowSource, traditional, suppressContinuationTopSpacing);
    const pageContentHeight = getFollowingCellPagesHeight(curPage, cache, sectionBreakConfig, traditional, traditional && !isRepeatRow && row >= cache.repeatRows.length) - nextBorderHeight;
    const newRowContinuesTable = skeTables.length > 1 || currentTable.rows.length > 0;
    const newRowBorderHeight = getTableBorderHeight(table, rowSource, rowSource, traditional, suppressContinuationTopSpacing && newRowContinuesTable, traditional && hasFollowingRows);
    const availableHeight = getAvailableHeight(curPage, cache, true) - newRowBorderHeight;
    const minimumHeight = traditional && rowSource.trHeight.hRule === TableRowHeightRule.AT_LEAST ? getRowMinimumHeight(table, row, true) : 0;
    // An oversized minimum must not prevent a row from splitting across pages.
    const needOpenNewTable = cache.remainHeight <= firstBorderHeight || cache.rowOpensNextPage === row ||
        opensPageForKeepNext(cache, currentTable, row, isRepeatRow) ||
        (minimumHeight <= availableHeight && minimumHeight + firstBorderHeight > cache.remainHeight);
    const firstCellPageHeight = canRowSplit
        ? (needOpenNewTable ? availableHeight : cache.remainHeight - firstBorderHeight)
        : getWholeRowAvailableHeight(curPage, cache, sectionBreakConfig, true) - newRowBorderHeight;
    const hasRepeatHeader = !isRepeatRow && row >= cache.repeatRows.length;
    const nestedCellPageHeights = traditional
        ? getNestedCellPageHeights(curPage, cache, sectionBreakConfig, firstCellPageHeight, nextBorderHeight, hasRepeatHeader) ??
        getBodyCellPageHeights(ctx, curPage, cache, sectionBreakConfig, firstCellPageHeight, nextBorderHeight, hasRepeatHeader)
        : undefined;
    return { opensNewPage: canRowSplit && needOpenNewTable, firstBorderHeight, nextBorderHeight, minimumHeight, firstCellPageHeight, pageContentHeight, availableHeight, canRowSplit, suppressContinuationTopSpacing, nestedCellPageHeights };
}

/**
 * Whether the rows of a table can be kept with the next ones (getKeepNextOpening): in a table of the body of a Word
 * document that is not floating. A table in a cell keeps its rows as they are, as before.
 */
function keepsRowsWithNext(table: ITable, curPage: IDocumentSkeletonPage, sectionBreakConfig: ISectionBreakConfig): boolean {
    return curPage.type !== DocumentSkeletonPageType.CELL && table.textWrap !== TableTextWrapType.WRAP &&
        isTraditionalDocumentCompatibility(sectionBreakConfig.documentCompatibilityPolicy ?? getDocumentCompatibilityPolicy());
}

/** Whether the first slice of a table is at the top of its page: the table opens it, or goes to the next one. */
function firstSliceOpensPage(
    slices: IDocumentSkeletonTable[],
    cache: ICreateTableCache,
    curPage: IDocumentSkeletonPage,
    availableHeight: number
): boolean {
    return cache.fromCurrentPage === false || endsPastRoom(slices[0].height, availableHeight) ||
        availableHeight >= curPage.pageHeight - curPage.marginTop - curPage.marginBottom - 1;
}

/** Whether a row opens a page of its own for the rows kept with the next one (getKeepNextOpening), here. */
function opensPageForKeepNext(cache: ICreateTableCache, currentTable: IDocumentSkeletonTable, row: number, isRepeatRow: boolean): boolean {
    return !isRepeatRow && cache.rowsOpeningPage?.has(row) === true && currentTable.rows.some((part) => !part.isRepeatRow);
}

function canReusePrecomputedTableRow(
    curPage: IDocumentSkeletonPage,
    cache: ICreateTableCache,
    rowSource: ITableRow,
    sectionBreakConfig: ISectionBreakConfig,
    precomputedRow?: IDocumentSkeletonRow,
    borderHeight = 0,
    minimumHeight = 0
): precomputedRow is IDocumentSkeletonRow {
    const canRowSplit = rowSource.cantSplit !== BooleanNumber.TRUE && rowSource.trHeight.hRule !== TableRowHeightRule.EXACT;
    const pageHeight = canRowSplit ? getAvailableHeight(curPage, cache, false) : getWholeRowAvailableHeight(curPage, cache, sectionBreakConfig, false);
    return precomputedRow != null &&
        precomputedRow.parent?.hasPageBreak !== true &&
        precomputedRow.height + borderHeight <= pageHeight &&
        (cache.remainHeight <= 0 || !canRowSplit || precomputedRow.height + borderHeight <= cache.remainHeight ||
            Math.max(minimumHeight, getRowFirstLineHeight(precomputedRow)) + borderHeight > cache.remainHeight);
}

function getRowFirstLineHeight(row: IDocumentSkeletonRow): number {
    let minimum = Number.POSITIVE_INFINITY;
    for (const [index, cell] of row.cells.entries()) {
        if (isCoveredTableCell(row.rowSource.tableCells[index])) {
            continue;
        }
        const line = cell.sections[0]?.columns[0]?.lines[0];
        if (!line || cell.cellTextDirection || cell.skeTables.size > 0 || cell.skeDrawings.size > 0 || cell.skeColumnGroups.size > 0) {
            return 0;
        }
        minimum = Math.min(minimum, cell.marginTop + line.top + line.lineHeight + cell.marginBottom);
    }
    // If no first line fits, keep the original row intact on the next page.
    // Splitting it first can move both fragments there and add a spurious border.
    return Number.isFinite(minimum) ? minimum : 0;
}

function reconcileTableRowFragments(
    rowSkeletons: IDocumentSkeletonRow[],
    rowHeights: number[],
    rowSource: ITableRow,
    viewModel: DocumentViewModel,
    lastCellPageIndexes: Map<number, number>,
    availableHeight: number,
    canRowSplit: boolean,
    traditional: boolean,
    precomputedRow?: IDocumentSkeletonRow
): void {
    if (traditional && rowSkeletons.length > 1 && precomputedRow &&
        precomputedRow.parent?.hasPageBreak !== true &&
        precomputedRow.height <= availableHeight &&
        rowSkeletons[0].cells.some((cell, column) =>
            !isCoveredTableCell(rowSource.tableCells[column]) &&
            cell.height === 0 && (precomputedRow.cells[column]?.height ?? 0) > 0
        )) {
        // A paragraph constraint can move all text in one cell off the first
        // fragment. Keep its sibling cells with it when the whole row fits.
        rowSkeletons.splice(0, rowSkeletons.length, precomputedRow);
        rowHeights.splice(0, rowHeights.length, precomputedRow.height);
    }

    if (traditional && canRowSplit && rowSkeletons.length > 1) {
        for (let index = 0; index < rowSkeletons.length - 1; index++) {
            const fragment = rowSkeletons[index];
            let trimmed = false;
            fragment.cells.forEach((cell, column) => {
                if (lastCellPageIndexes.get(column) === index && getCellPageLayoutHeight(cell, viewModel, rowSource) > availableHeight && trimCompletedCellAfterSpacing(cell)) {
                    trimmed = true;
                }
            });
            if (trimmed) {
                rowHeights[index] = fragment.cells.reduce((height, cell, column) => isCoveredTableCell(rowSource.tableCells[column])
                    ? height
                    : Math.max(height, getCellPageLayoutHeight(cell, viewModel, rowSource)), 0);
            }
        }
    }
}

/**
 * The heights of the parts of a row, and of the pages of their cells. A part is at most as high as the room of its page:
 * the first what is left of the page it starts on, a later one the height its cells were laid out for on its own page
 * (pageHeights, the heights the row's notes leave or the pages of the cell that holds the table), or the content height
 * of a page. Cut to the height of the first page, the parts of a row whose later pages are higher (a first page with a
 * taller header) held more than their height: the rows inside a table nested in them went past it, under the notes, and
 * were lost (the verifier's probes v15-doppia-prima-alta, B2P of the fifteenth check).
 */
function sizeTableRowFragments(
    rowSkeletons: IDocumentSkeletonRow[],
    rowHeights: number[],
    table: ITable,
    row: number,
    cache: ICreateTableCache,
    availableHeight: number,
    pageContentHeight: number,
    traditional: boolean,
    pageHeights?: readonly number[]
): void {
    const { hRule, val } = table.tableRows[row].trHeight;
    if (hRule === TableRowHeightRule.AT_LEAST && rowHeights.length > 0) {
        // Word also reserves the row minimum on its final continuation. Earlier
        // fragments can use the space left on their page without padding it again.
        const contentHeight = traditional
            ? rowHeights[rowHeights.length - 1]
            : rowHeights.reduce((total, height) => total + height, 0);
        rowHeights[rowHeights.length - 1] += Math.max(0, getRowMinimumHeight(table, row, traditional) - contentHeight);
    }

    for (const rowSke of rowSkeletons) {
        // Update row height.
        const rowIndex = rowSkeletons.indexOf(rowSke);

        if (hRule === TableRowHeightRule.EXACT) {
            rowHeights[rowIndex] = val.v + getSeparatedRowHeightInset(table, row);
        }

        rowHeights[rowIndex] = Math.min(rowHeights[rowIndex], rowIndex === 0 ? availableHeight : pageHeights?.[rowIndex] ?? pageContentHeight);

        let left = getOmittedGridWidth(table, rowSke.index, 'before');
        // Set row height to cell page height.
        for (let col = 0; col < rowSke.cells.length; col++) {
            const cellPageSkeleton = rowSke.cells[col];
            if (cellPageSkeleton == null) {
                continue;
            }

            cellPageSkeleton.left = left;
            cellPageSkeleton.pageHeight = rowHeights[rowIndex];

            if (shouldAdvanceTableCellLeft(table, rowSke.index, col)) {
                left += cellPageSkeleton.pageWidth;
            }

            cache.tableWidth = Math.max(cache.tableWidth, left);
        }

        cache.tableWidth = Math.max(cache.tableWidth, left + getOmittedGridWidth(table, rowSke.index, 'after'));

        // Set row Skeleton height.
        rowSke.height = rowHeights[rowIndex];
    }
}

function dealWithTableRow(
    ctx: ILayoutContext,
    curPage: IDocumentSkeletonPage,
    skeTables: IDocumentSkeletonTable[],
    viewModel: DocumentViewModel,
    sectionBreakConfig: ISectionBreakConfig,
    rowNode: DataStreamTreeNode,
    row: number,
    table: ITable,
    cache: ICreateTableCache,
    isRepeatRow = false,
    precomputedRow?: IDocumentSkeletonRow,
    preparedCellPages?: Map<number, IDocumentSkeletonPage[]>,
    cellPageHeights?: readonly number[],
    keepHeights = false
): number[] | undefined {
    const documentCompatibilityPolicy = sectionBreakConfig.documentCompatibilityPolicy ?? getDocumentCompatibilityPolicy();
    const { children: cellNodes, startIndex, endIndex } = rowNode;
    const rowSource = table.tableRows[row];
    const traditional = isTraditionalDocumentCompatibility(documentCompatibilityPolicy);
    const { opensNewPage, firstBorderHeight, nextBorderHeight, minimumHeight, firstCellPageHeight, pageContentHeight, availableHeight, canRowSplit, suppressContinuationTopSpacing, nestedCellPageHeights } =
        getTableRowPageHeights(ctx, curPage, skeTables, table, row, cache, traditional, sectionBreakConfig, isRepeatRow);
    const precomputedRowFits = !isRepeatRow && cellPageHeights == null && canReusePrecomputedTableRow(curPage, cache, rowSource, sectionBreakConfig, precomputedRow, firstBorderHeight, minimumHeight);
    const rowSkeletons: IDocumentSkeletonRow[] = precomputedRowFits ? [precomputedRow] : [];
    let curTableSkeleton = getCurTableSkeleton(skeTables);

    const rowHeights = precomputedRowFits ? [precomputedRow.height] : [0];
    const forcedPageBreakRows = new WeakSet<IDocumentSkeletonRow>();
    const lastCellPageIndexes = new Map<number, number>();

    for (const cellNode of precomputedRowFits ? [] : cellNodes) {
        const col = cellNodes.indexOf(cellNode);
        const cellConfig = rowSource.tableCells[col];
        if (isCoveredTableCell(cellConfig)) {
            if (rowSkeletons.length === 0) {
                rowSkeletons.push(createNullRowSkeletonWithCells(
                    ctx,
                    sectionBreakConfig,
                    table,
                    row,
                    startIndex,
                    endIndex,
                    rowSource,
                    isRepeatRow
                ));
            }
            // a row without cells of its own, as the table laid out whole measured it (VR1)
            rowHeights[0] = Math.max(
                rowHeights[0],
                precomputedRow?.cells[col] != null
                    ? getCoveredRowHeight(precomputedRow.cells[col])
                    : measureCoveredRowHeight(ctx, viewModel, cellNode, sectionBreakConfig, table, row, col)
            );
            continue;
        }

        const cellPageSkeletons = preparedCellPages?.get(col) ??
            createSkeletonCellPages(
                ctx,
                viewModel,
                cellNode,
                sectionBreakConfig,
                table,
                row,
                col,
                firstCellPageHeight,
                pageContentHeight,
                joinRowPageHeights(cellPageHeights, nestedCellPageHeights)
            );
        lastCellPageIndexes.set(col, cellPageSkeletons.length - 1);
        while (rowSkeletons.length < cellPageSkeletons.length) {
            rowSkeletons.push(createNullRowSkeletonWithCells(
                ctx,
                sectionBreakConfig,
                table,
                row,
                startIndex,
                endIndex,
                rowSource,
                isRepeatRow
            ));
        }

        while (rowHeights.length < cellPageSkeletons.length) {
            rowHeights.push(0);
        }

        for (const cellPageSkeleton of cellPageSkeletons) {
            const cellPageHeight = getCellPageLayoutHeight(cellPageSkeleton, viewModel, rowSource);
            const pageIndex = cellPageSkeletons.indexOf(cellPageSkeleton);
            const rowSke = rowSkeletons[pageIndex];

            // A rendered page boundary inside a cell is a structural split, even when an
            // ancestor cell is measured with infinite height. Propagating that boundary
            // through each enclosing table keeps deeply nested DOCX tables on the same
            // physical pages without persisting any format-specific layout side channel.
            // A natural continuation also starts a page when the row is measured
            // against finite space; nested infinite-height measurement may combine it.
            if (pageIndex > 0 && (cellPageSkeleton.isExplicitPageBreak === true ||
                (traditional && Number.isFinite(cache.remainHeight) && cellPageSkeleton.isNaturalPageOverflow === true))) {
                forcedPageBreakRows.add(rowSke);
            }

            cellPageSkeleton.parent = rowSke;
            rowSke.cells[col] = cellPageSkeleton;
            rowHeights[pageIndex] = Math.max(rowHeights[pageIndex], cellPageHeight);
        }
    }

    reconcileTableRowFragments(rowSkeletons, rowHeights, rowSource, viewModel, lastCellPageIndexes, availableHeight, canRowSplit, traditional, precomputedRow);
    // A row that cannot split keeps the height it was measured for, that of the page it goes on (it may be the next).
    sizeTableRowFragments(rowSkeletons, rowHeights, table, row, cache, canRowSplit ? availableHeight : firstCellPageHeight, pageContentHeight, traditional, joinRowPageHeights(cellPageHeights, nestedCellPageHeights));

    if (!isRepeatRow && cache.notes && !keepHeights) {
        let nextHeights: number[] | undefined;
        if (canRowSplit) {
            // A row that starts the next page is measured against that page, not against what is left of this one.
            const measured = cache.notes.measureRow(curTableSkeleton, rowSkeletons, cellPageHeights, opensNewPage, [firstBorderHeight, nextBorderHeight]);
            if (measured === 'next-page') {
                // Its first part cannot end on this page: the row is laid out again as opening the next one.
                cache.rowOpensNextPage = row;
                nextHeights = [];
            } else {
                nextHeights = measured;
            }
        } else if (cache.notes.renumberWholeRow(curTableSkeleton, rowSkeletons, cache.remainHeight)) {
            nextHeights = [];
        }
        if (nextHeights) {
            const lists = ctx.skeletonResourceReference.skeListLevel;
            if (lists) {
                rollbackListCache(lists, rowNode);
                if (curPage.type === DocumentSkeletonPageType.BODY && curPage.segmentId === '' && rowNode.parent != null) {
                    recordTableListRollback(ctx, rowNode.parent.startIndex, row);
                }
            }
            return nextHeights;
        }
    }

    if (!isRepeatRow && row < cache.repeatRows.length) {
        cache.repeatRowsHeight += rowHeights.reduce((total, height) => total + height, 0);
    }

    // Handle vertical alignment in cell.
    const isSplitRow = rowSkeletons.length > 1;
    for (const rowSkeleton of rowSkeletons) {
        _verticalAlignInCell(rowSkeleton, rowSource, isSplitRow);
    }

    let firstPart = true;
    while (rowSkeletons.length > 0) {
        const rowSkeleton = rowSkeletons.shift()!;
        const lastRow = curTableSkeleton.rows[curTableSkeleton.rows.length - 1];
        const suppressBottomSpacing = traditional && (rowSkeletons.length > 0 || row < table.tableRows.length - 1);
        const borderHeight = getTableBorderHeight(table, curTableSkeleton.rows[0]?.rowSource ?? rowSource, rowSource, traditional, suppressContinuationTopSpacing && skeTables.length > 1, suppressBottomSpacing);
        const hasTrailingParagraphSpace = rowSkeleton.cells.some((cell) => getCellTrailingParagraphSpacing(cell) > 0);
        // The row, with the borders it adds to the slice, passes what is left of the page as a line passes its room;
        // one that opens a page for the rows kept with the next one goes on the next page.
        const geometryOverflow =
            (firstPart && opensPageForKeepNext(cache, curTableSkeleton, row, isRepeatRow)) ||
            cache.remainHeight <= 0 ||
            forcedPageBreakRows.has(rowSkeleton) ||
            endsPastRoom(rowSkeleton.height + borderHeight, cache.remainHeight);
        let remainingWithNotes = geometryOverflow ? undefined : cache.notes?.append(curTableSkeleton, rowSkeleton, borderHeight);
        const shouldOpenNewTable = geometryOverflow || (cache.notes != null && remainingWithNotes == null);

        if (shouldOpenNewTable && firstPart && !geometryOverflow && rowSkeletons.length > 0 && !opensNewPage &&
            !isRepeatRow && cache.rowOpensNextPage !== row && cache.notes?.opensPage(curTableSkeleton) !== true) {
            // The first part of a row that splits cannot stay with its notes on this page. It was measured for what
            // is left of the page: on the next page it would keep that height and leave the rest of the row to the
            // page after. The row is laid out again as opening the next page, where Word moves it whole (probe
            // righe-minime-note).
            cache.rowOpensNextPage = row;
            return [];
        }
        firstPart = false;

        if (shouldOpenNewTable) {
            // Every new slice is on the next page, also after a page where no row of the table fitted (a table that
            // starts at the foot of a cell page): its height is that of the page it is on (a table inside a cell of a
            // row that a note shortens on one page took that height on the page after it too).
            cache.slicePageOffset = (cache.slicePageOffset ?? 0) + 1;
            cache.slicePageHeight = getContinuationPageHeight(curPage, sectionBreakConfig, cache.slicePageOffset);
            if (traditional && curPage.type !== DocumentSkeletonPageType.CELL) {
                // A slice of a table of the body has the room of its own page, which a header or a footer of its own
                // can make lower or higher than the page the table started on (B2M).
                const room = getBodyPageRoom(ctx, curPage, sectionBreakConfig, cache.slicePageOffset);
                cache.sliceRoom = Math.abs(room - (curPage.pageHeight - curPage.marginTop - curPage.marginBottom)) < 1e-6 ? undefined : room;
            }
            cache.notes?.nextPage();
            if ((cache.notes || hasTrailingParagraphSpace) && skeTables.length === 1 && curTableSkeleton.rows.length === 0) {
                cache.fromCurrentPage = false;
            }
            cache.remainHeight = getAvailableHeight(curPage, cache, row !== 0 && (traditional || rowSkeleton.index !== lastRow?.index));
            cache.rowTop = 0;

            if (curTableSkeleton.rows.length > 0) {
                curTableSkeleton = getNullTableSkeleton(startIndex, endIndex, table);
                skeTables.push(curTableSkeleton);

                // Word repeats leading headers even when the body row continues across pages.
                if (cache.repeatRows.length > 0 && isRepeatRow === false && row >= cache.repeatRows.length && (traditional || rowSkeleton.index !== lastRow.index)) {
                    cache.remainHeight = getAvailableHeight(curPage, cache, false);
                    cache.repeatRows.forEach((repeatRow, repeatRowIndex) => {
                        dealWithTableRow(
                            ctx,
                            curPage,
                            skeTables,
                            viewModel,
                            sectionBreakConfig,
                            repeatRow,
                            repeatRowIndex,
                            table,
                            cache,
                            true
                        );
                    });
                }
            }
            // The row opens a slice: the slice's borders are those of a slice of this row alone.
            const sliceBorderHeight = getTableBorderHeight(table, rowSource, rowSource, traditional, suppressContinuationTopSpacing && skeTables.length > 1, suppressBottomSpacing);
            remainingWithNotes = cache.notes?.append(getCurTableSkeleton(skeTables), rowSkeleton, sliceBorderHeight);
            while (remainingWithNotes == null && cache.notes?.hasContinuation()) {
                cache.notes.nextPage();
                remainingWithNotes = cache.notes.append(getCurTableSkeleton(skeTables), rowSkeleton, sliceBorderHeight);
            }
        }

        curTableSkeleton = getCurTableSkeleton(skeTables);

        rowSkeleton.top = cache.rowTop;
        curTableSkeleton.height += rowSkeleton.height;

        curTableSkeleton.rows.push(rowSkeleton);
        rowSkeleton.parent = curTableSkeleton;
        cache.remainHeight = remainingWithNotes ?? cache.remainHeight - rowSkeleton.height;

        cache.rowTop += rowSkeleton.height;
    }
}

/**
 * The height of the page the next slice of a table goes on. A body page is as high as the page the table started
 * on; a cell page (a table inside a cell) as the cell's page with that number, which the row that holds the cell
 * measured for that page (sectionBreakConfig.cellPageHeights) or the cell's full page height.
 */
function getContinuationPageHeight(curPage: IDocumentSkeletonPage, sectionBreakConfig: ISectionBreakConfig, slice: number): number {
    if (curPage.type !== DocumentSkeletonPageType.CELL) {
        return curPage.pageHeight;
    }
    const pageNumber = (curPage.pageNumber ?? 1) + slice;
    const height = sectionBreakConfig.cellPageHeights?.[pageNumber - 1] ?? sectionBreakConfig.pageSize?.height;
    return height != null && Number.isFinite(height) ? height : curPage.pageHeight;
}

function getCellTrailingParagraphSpacing(cell: IDocumentSkeletonPage): number {
    const section = cell.sections[cell.sections.length - 1];
    const column = section?.columns[section.columns.length - 1];
    const line = column?.lines[column.lines.length - 1];
    const spacing = Math.max(0, line?.spaceBelowApply ?? 0);
    return section && line && Math.abs(cell.height - section.top - line.top - line.lineHeight - spacing) < 1e-6 ? spacing : 0;
}

function trimCompletedCellAfterSpacing(cell: IDocumentSkeletonPage): boolean {
    if (cell.skeTables.size > 0 || cell.skeDrawings.size > 0 || (cell.skeColumnGroups?.size ?? 0) > 0) {
        return false;
    }
    const section = cell.sections[cell.sections.length - 1];
    const column = section?.columns[section.columns.length - 1];
    const line = column?.lines[column.lines.length - 1];
    const spacing = getCellTrailingParagraphSpacing(cell);
    const capacity = cell.pageHeight - cell.marginTop - cell.marginBottom;
    if (!section || !line || spacing === 0 || !Number.isFinite(capacity) || cell.height <= capacity) {
        return false;
    }
    const contentBottom = section.top + line.top + line.lineHeight;
    const hasVisibleText = column!.lines.some((candidate) => candidate.paragraphIndex === line.paragraphIndex &&
        candidate.divides.some((divide) => divide.glyphGroup.some((glyph) => glyph.width > 0 && glyph.raw.trim().length > 0)));
    // Only remove measured trailing whitespace. Empty paragraphs, overflowing
    // text and embedded content must retain their complete layout extent.
    if (!hasVisibleText || contentBottom > capacity + 1e-6 || Math.abs(cell.height - contentBottom - spacing) > 1e-6) {
        return false;
    }
    cell.height = Math.max(contentBottom, capacity);
    return true;
}

/**
 * The header rows a table repeats at the top of its slices after the first. Word repeats those of a table of the body
 * only: a table inside a cell keeps its header rows at its start, and its parts on the next pages begin with the rows
 * that follow (the verifier's probes v8-intestazione-52, -55 and -58: Word begins pages 2 and 3 with the rows of the
 * nested table, the engine repeated its header row there and the table ran two rows ahead to its end; the same table
 * in the body, v8-intestazione-corpo, repeats it, as the engine does).
 */
function getLeadingRepeatHeaderRows(
    table: ITable,
    rowNodes: DataStreamTreeNode[],
    curPage: IDocumentSkeletonPage,
    sectionBreakConfig: ISectionBreakConfig
): DataStreamTreeNode[] {
    if (curPage.type === DocumentSkeletonPageType.CELL &&
        isTraditionalDocumentCompatibility(sectionBreakConfig.documentCompatibilityPolicy ?? getDocumentCompatibilityPolicy())) {
        return [];
    }
    const repeatRows: DataStreamTreeNode[] = [];

    for (let index = 0; index < rowNodes.length; index++) {
        if (table.tableRows[index]?.repeatHeaderRow !== BooleanNumber.TRUE) {
            break;
        }

        repeatRows.push(rowNodes[index]);
    }

    return repeatRows.length === rowNodes.length ? [] : repeatRows;
}

function _verticalAlignInCell(
    rowSkeleton: IDocumentSkeletonRow,
    rowSource: ITableRow,
    isSplitRow = false,
    mergedOnly = false
) {
    for (let i = 0; i < rowSource.tableCells.length; i++) {
        const cellConfig = rowSource.tableCells[i];
        if (mergedOnly && (cellConfig.rowSpan ?? 1) <= 1) {
            continue;
        }

        const cellPageSkeleton = rowSkeleton.cells[i];

        if (cellPageSkeleton == null) {
            continue;
        }

        const { vAlign = VerticalAlignmentType.CONTENT_ALIGNMENT_UNSPECIFIED } = cellConfig;
        const { originMarginTop, originMarginBottom } = cellPageSkeleton;
        const isVerticalCell = cellPageSkeleton.cellTextDirection === 'tbRlV';
        const pageHeight = isVerticalCell ? cellPageSkeleton.pageWidth : cellPageSkeleton.pageHeight;
        const height = isVerticalCell ? cellPageSkeleton.width : cellPageSkeleton.height;

        let marginTop = originMarginTop;

        // Word applies cell vertical alignment to an unsplit row as a whole. Centering or bottom-aligning
        // every continuation fragment independently creates large blank areas and clipped text.
        if (!isSplitRow) {
            switch (vAlign) {
                case VerticalAlignmentType.TOP: {
                    marginTop = originMarginTop;
                    break;
                }
                case VerticalAlignmentType.CENTER: {
                    marginTop = (pageHeight - height) / 2;
                    break;
                }
                case VerticalAlignmentType.BOTTOM: {
                    marginTop = pageHeight - height - originMarginBottom;
                    break;
                }
                default:
                    break;
            }
        }

        marginTop = Math.max(originMarginTop, marginTop);

        // Cell margins also carry text alignment. Page/margin anchors must stay fixed when that offset changes.
        const alignmentDelta = marginTop - cellPageSkeleton.marginTop;
        cellPageSkeleton.skeDrawings?.forEach((drawing) => {
            const { layoutType, docTransform } = drawing.drawingOrigin;
            const relativeFrom = docTransform.positionV.relativeFrom;
            if (
                layoutType !== PositionedObjectLayoutType.INLINE &&
                (relativeFrom === ObjectRelativeFromV.PAGE || relativeFrom === ObjectRelativeFromV.MARGIN)
            ) {
                drawing.aTop -= alignmentDelta;
            }
        });
        cellPageSkeleton.marginTop = marginTop;
    }
}

function createNullRowSkeletonWithCells(
    ctx: ILayoutContext,
    sectionBreakConfig: ISectionBreakConfig,
    table: ITable,
    row: number,
    startIndex: number,
    endIndex: number,
    rowSource: ITableRow,
    isRepeatRow = false
): IDocumentSkeletonRow {
    const rowSkeleton = _getNullTableRowSkeleton(startIndex, endIndex, row, rowSource, isRepeatRow);
    const colCount = rowSource.tableCells.length;

    rowSkeleton.cells = Array.from({ length: colCount }, (_, col) =>
        createMergedAwareNullCellPage(ctx, sectionBreakConfig, table, row, col, rowSkeleton));

    return rowSkeleton;
}

function createMergedCoveredCellPage(
    ctx: ILayoutContext,
    sectionBreakConfig: ISectionBreakConfig,
    table: ITable,
    row: number,
    col: number,
    rowSkeleton: IDocumentSkeletonRow
): IDocumentSkeletonPage {
    return createMergedAwareNullCellPage(ctx, sectionBreakConfig, table, row, col, rowSkeleton);
}

function applyMergedCellSpanHeights(tableSkeleton: IDocumentSkeletonTable): void {
    const tableRows = tableSkeleton.tableSource?.tableRows ?? [];
    if (tableRows.length === 0) {
        return;
    }

    const skeletonRowsByIndex = new Map(tableSkeleton.rows.map((row) => [row.index, row]));

    tableRows.forEach((rowSource, rowIndex) => {
        rowSource.tableCells.forEach((cellConfig, columnIndex) => {
            const rowSpan = cellConfig.rowSpan ?? 1;
            const columnSpan = cellConfig.columnSpan ?? 1;
            if (rowSpan <= 1 && columnSpan <= 1) {
                return;
            }

            const masterRow = skeletonRowsByIndex.get(rowIndex);
            const masterCell = masterRow?.cells[columnIndex];
            if (!masterCell || (masterCell as IDocumentSkeletonPage & { isMergedCellCovered?: boolean }).isMergedCellCovered) {
                return;
            }

            let pageHeight = 0;
            for (let row = rowIndex; row < rowIndex + rowSpan; row++) {
                pageHeight += skeletonRowsByIndex.get(row)?.height ?? 0;
            }

            if (pageHeight > 0) {
                masterCell.pageHeight = pageHeight;
            }
        });
    });
}

function resolveMergedRowHeights(tableSkeleton: IDocumentSkeletonTable): boolean {
    const rows = tableSkeleton.rows;
    const sources = tableSkeleton.tableSource.tableRows;
    if (!sources.some((row) => row.tableCells.some((cell) => (cell.rowSpan ?? 1) > 1))) {
        return false;
    }

    // A merged cell constrains the combined height of its rows, not just the first row.
    // First measure independent cells and explicit row minima, then satisfy each span.
    const cellHeight = (cell: IDocumentSkeletonPage) =>
        cell.height + (cell.originMarginTop ?? 0) + (cell.originMarginBottom ?? 0);
    for (const row of rows) {
        const source = sources[row.index];
        const { hRule, val } = source.trHeight;
        // the cell that opens a merge has no height here: its content is shared by the rows it spans, below, but as the
        // first of a row without cells of its own the height of its last paragraph's mark (measureMarkRowHeight); a
        // covered cell only as the first of a row without cells of its own (measureCoveredRowHeight)
        const contentHeight = row.cells.reduce((height, cell, column) =>
            (source.tableCells[column].rowSpan ?? 1) > 1 || isCoveredTableCell(source.tableCells[column])
                ? Math.max(height, getCoveredRowHeight(cell))
                : Math.max(height, cellHeight(cell)), 0);
        row.height = contentHeight;
        if (hRule === TableRowHeightRule.EXACT) {
            row.height = val.v + getSeparatedRowHeightInset(tableSkeleton.tableSource, row.index);
        } else if (hRule === TableRowHeightRule.AT_LEAST) {
            row.height = Math.max(contentHeight, getRowMinimumHeight(tableSkeleton.tableSource, row.index, true));
        }
    }

    for (const row of rows) {
        sources[row.index].tableCells.forEach((source, column) => {
            if ((source.rowSpan ?? 1) <= 1) {
                return;
            }
            const span = rows.slice(row.index, row.index + source.rowSpan!);
            const extraHeight = cellHeight(row.cells[column]) - span.reduce((height, item) => height + item.height, 0);
            const expandable = span.filter((item) => sources[item.index].trHeight.hRule !== TableRowHeightRule.EXACT);
            if (extraHeight > 0 && expandable.length > 0) {
                // Extending a vertical merge must not move boundaries between its
                // preceding rows. Word puts the deficit into the final flexible row.
                expandable[expandable.length - 1].height += extraHeight;
            }
        });
    }

    let top = 0;
    for (const row of rows) {
        row.top = top;
        top += row.height;
        for (const cell of row.cells) {
            cell.pageHeight = row.height;
        }
    }
    tableSkeleton.height = top;
    return true;
}

function createMergedAwareNullCellPage(
    ctx: ILayoutContext,
    sectionBreakConfig: ISectionBreakConfig,
    table: ITable,
    row: number,
    col: number,
    rowSkeleton: IDocumentSkeletonRow
): IDocumentSkeletonPage {
    const { page: cellSkeleton, verticalCellWidth } = createNullCellPage(
        ctx,
        sectionBreakConfig,
        table,
        row,
        col
    );
    if (verticalCellWidth != null) {
        cellSkeleton.pageHeight = cellSkeleton.pageWidth;
        cellSkeleton.pageWidth = verticalCellWidth;
        cellSkeleton.cellTextDirection = 'tbRlV';
    }

    cellSkeleton.parent = rowSkeleton;
    if (isCoveredTableCell(table.tableRows[row].tableCells[col])) {
        Object.assign(cellSkeleton, { isMergedCellCovered: true });
    }

    return cellSkeleton;
}

function shouldAdvanceTableCellLeft(table: ITable, row: number, col: number): boolean {
    const cellConfig = table.tableRows[row]?.tableCells[col];
    if (!isCoveredTableCell(cellConfig)) {
        return true;
    }

    const masterCell = findMergedMasterCell(table, row, col);
    if (masterCell == null) {
        return true;
    }

    return masterCell.row !== row;
}

function findMergedMasterCell(table: ITable, row: number, col: number): Nullable<{ row: number; col: number }> {
    for (let rowIndex = 0; rowIndex <= row; rowIndex++) {
        const rowSource = table.tableRows[rowIndex];
        if (rowSource == null) {
            continue;
        }

        for (let columnIndex = 0; columnIndex < rowSource.tableCells.length; columnIndex++) {
            const cellConfig = rowSource.tableCells[columnIndex];
            if (isCoveredTableCell(cellConfig)) {
                continue;
            }

            const rowSpan = Math.max(1, cellConfig.rowSpan ?? 1);
            const columnSpan = Math.max(1, cellConfig.columnSpan ?? 1);
            if (rowSpan <= 1 && columnSpan <= 1) {
                continue;
            }

            const containsRow = row >= rowIndex && row < rowIndex + rowSpan;
            const containsColumn = col >= columnIndex && col < columnIndex + columnSpan;
            if (containsRow && containsColumn) {
                return { row: rowIndex, col: columnIndex };
            }
        }
    }

    return null;
}

/**
 * The height of a row of a Word document without cells of its own, whose first cell continues a vertical merge and
 * whose other cells start or continue one, on that first cell (VR1 of the twenty-ninth check: such rows had no
 * height, and tables of 120 pt in Word were 36 pt in the verifier's p29-unioni-lati3 and -lati4). Word makes the row as
 * high as the last paragraph of its first cell, empty, with its spacing and line spacing, plus the largest margins of
 * the row's cells; the text and the other paragraphs of that cell and the other cells count for nothing, and in a row
 * with cells of its own the covered cells add nothing (probes vr1-coperte to vr1-coperte5 rendered by Word for Windows:
 * the mark in Arial 20 of the last paragraph of the first cell makes the row 23.5 pt high, that of the second cell or of
 * an earlier paragraph 12 pt). The converter keeps that paragraph in the covered cell (WordConversion::
 * coveredRowParagraph), which draws nothing; the margins of a cell page are the largest of its row, with the borders
 * (getRowVerticalInset). A row whose first cell starts a merge is as high as its own last paragraph in Word too, which
 * this does not lay out: no such row in the documents of the bench. 0 for every other cell and in documents not of
 * Word.
 */
function measureCoveredRowHeight(
    ctx: ILayoutContext,
    viewModel: DocumentViewModel,
    cellNode: DataStreamTreeNode,
    sectionBreakConfig: ISectionBreakConfig,
    table: ITable,
    row: number,
    col: number
): number {
    const cells = table.tableRows[row]?.tableCells ?? [];
    if (
        col !== 0 ||
        !isCoveredTableCell(cells[0]) ||
        !cells.every((cell) => isCoveredTableCell(cell) || (cell.rowSpan ?? 1) > 1) ||
        !isTraditionalDocumentCompatibility(sectionBreakConfig.documentCompatibilityPolicy ?? getDocumentCompatibilityPolicy())
    ) {
        return 0;
    }
    return getCellPagesLayoutHeight(
        createSkeletonCellPages(ctx, viewModel, cellNode, sectionBreakConfig, table, row, col),
        false,
        viewModel,
        table.tableRows[row]
    );
}

/**
 * VR2: a row of a Word table without cells of its own whose first cell opens a vertical merge is as high in Word as the
 * mark of the last paragraph of that cell laid out alone, empty, with the cell's margins and borders (Word for Windows,
 * probes vr1-coperte3 and vr1-coperte4 of the bench, W1-W4 and X1-X3: text in Arial 20 with its mark in 10 makes the row
 * 12 pt high, text in 10 with its mark in 20 23.5 pt, and a paragraph of three lines counts one); the merge's text is
 * shared by its rows as before. The mark is laid out alone in a cell of its own, of that row only (the padding below it
 * that of the row, not of the merge's last row), in a context with caches of its own, so that the layout of the merge's
 * text does not see it; not for a paragraph of a list, whose number Word's measure leaves out and this would count. 0
 * for every other cell.
 */
function measureMarkRowHeight(
    ctx: ILayoutContext,
    viewModel: DocumentViewModel,
    cellNode: DataStreamTreeNode,
    sectionBreakConfig: ISectionBreakConfig,
    table: ITable,
    row: number,
    col: number
): number {
    const cells = table.tableRows[row]?.tableCells ?? [];
    const sectionNode = cellNode.children[0];
    const last = sectionNode?.children.findLast((node) => node.nodeType === DataStreamTreeNodeType.PARAGRAPH);
    if (
        col !== 0 ||
        !((cells[0]?.rowSpan ?? 1) > 1) ||
        !cells.every((cell) => isCoveredTableCell(cell) || (cell.rowSpan ?? 1) > 1) ||
        last == null ||
        viewModel.getParagraph(last.endIndex)?.bullet != null ||
        !isTraditionalDocumentCompatibility(sectionBreakConfig.documentCompatibilityPolicy ?? getDocumentCompatibilityPolicy())
    ) {
        return 0;
    }
    const mark = DataStreamTreeNode.create(DataStreamTreeNodeType.PARAGRAPH, DataStreamTreeTokenType.PARAGRAPH);
    mark.startIndex = last.endIndex;
    mark.endIndex = last.endIndex;
    const section = DataStreamTreeNode.create(DataStreamTreeNodeType.SECTION_BREAK, `${DataStreamTreeTokenType.PARAGRAPH}${DataStreamTreeTokenType.SECTION_BREAK}`);
    section.startIndex = last.endIndex;
    section.endIndex = sectionNode.endIndex;
    section.children = [mark];
    mark.parent = section;
    const cell = DataStreamTreeNode.create(DataStreamTreeNodeType.TABLE_CELL);
    cell.startIndex = cellNode.startIndex;
    cell.endIndex = cellNode.endIndex;
    cell.children = [section];
    section.parent = cell;
    const isolated: ILayoutContext = {
        ...ctx,
        isDirty: false,
        layoutStartPointer: {},
        floatObjectsCache: new Map(),
        paragraphConfigCache: new Map(),
        paragraphsOpenNewPage: new Set(),
        footnoteLayout: undefined,
        skeletonResourceReference: {
            ...ctx.skeletonResourceReference,
            skeListLevel: new Map(),
            drawingAnchor: new Map(),
        },
    };
    const ownRow = {
        ...table,
        tableRows: table.tableRows.map((source, index) => index === row
            ? { ...source, tableCells: source.tableCells.map((own, column) => column === col ? { ...own, rowSpan: 1 } : own) }
            : source),
    };
    return getCellPagesLayoutHeight(
        createSkeletonCellPages(isolated, viewModel, cell, sectionBreakConfig, ownRow, row, col),
        false,
        viewModel,
        table.tableRows[row]
    );
}

/** The height measureCoveredRowHeight gave a covered cell, 0 for the others. */
function getCoveredRowHeight(cellPage: IDocumentSkeletonPage | undefined): number {
    return (cellPage as (IDocumentSkeletonPage & { coveredRowHeight?: number }) | undefined)?.coveredRowHeight ?? 0;
}

function isCoveredTableCell(cellConfig: ITableCell | undefined): boolean {
    return cellConfig?.rowSpan === 0 || cellConfig?.columnSpan === 0;
}

function getTableAvailableWidth(page: IDocumentSkeletonPage): number {
    return Math.max(0, page.pageWidth - (page.marginLeft ?? 0) - (page.marginRight ?? 0));
}

/** The table as its layout takes it: an autofit table of Word with its columns divided by their content. */
export function resolveTableForLayout(
    ctx: ILayoutContext,
    page: IDocumentSkeletonPage,
    viewModel: DocumentViewModel,
    tableNode: DataStreamTreeNode,
    config: ISectionBreakConfig,
    source: ITable
): ITable {
    // an autofit table of Word: its columns divided by their content, as Word divides them. Nested in a cell of a
    // fixed table it keeps its grid, as in Word 365 (two columns of 75 pt with short and with long text, two halves
    // of the cell at 100%); nested in an autofit table it is divided too.
    const parent = config.cellTableId ? viewModel.getTableSource(config.cellTableId) : undefined;
    const keepsGrid = parent != null && (parent as ITable & { wordAutoFit?: unknown }).wordAutoFit == null;
    const fitted = keepsGrid
        ? source
        : resolveWordAutoFitColumns(ctx, viewModel, tableNode, config, source, getTableAvailableWidth(page));
    const table = resolveTableLayoutColumns(
        fitted,
        getTableAvailableWidth(page),
        isTraditionalDocumentCompatibility(config.documentCompatibilityPolicy ?? getDocumentCompatibilityPolicy()),
        viewModel.getSnapshot?.()
    );
    const measured = precomputedTableSkeletons.get(ctx)?.get(tableNode);
    if (measured) {
        return { ...table, tableColumns: measured.tableSource.tableColumns };
    }
    return resolveTableAutoFitColumns(ctx, viewModel, tableNode, config, table, getTableAvailableWidth(page));
}

export function resolveTableLayoutColumns(
    source: ITable,
    availableWidth: number,
    traditional = false,
    document?: Partial<Pick<IDocumentData, 'styles' | 'documentStyle'>>
): ITable {
    let table = resolveTableBorderDefaults(resolveTableCellSpacing(source, document));
    const specified = table.size?.type === TableSizeType.SPECIFIED;
    let preferredWidth = specified
        ? table.size.width.u === NumberUnitType.PERCENT ? availableWidth * table.size.width.v / 100 : table.size.width.v
        : availableWidth;
    if (traditional && specified && table.size.width.u === NumberUnitType.PERCENT && table.legacyIndentAdjustment != null) {
        // Legacy Word percentage widths align cell text to the page margins;
        // the outer cell margins extend beyond that text width.
        const cells = table.tableRows[0]?.tableCells;
        const lastCell = cells?.[cells.length - 1];
        const endMargin = lastCell?.margin?.end?.v ?? table.cellMargin?.end?.v ?? 7.2;
        preferredWidth += Math.max(0, table.legacyIndentAdjustment.v) + Math.max(0, endMargin);
    }
    if (!Number.isFinite(preferredWidth) || preferredWidth <= 0) {
        return table;
    }
    preferredWidth -= getTableHorizontalBorderInset(table);
    if (table.tableColumns?.some((column) => !Number.isFinite(column.size?.width?.v) || column.size.width.v <= 0)) {
        // DOCX permits gridCol without w:w. Prefer cell widths before sharing
        // the unallocated table width among the remaining grid columns.
        const widths = table.tableColumns.map((column) => column.size?.width?.v > 0 ? column.size.width.v : 0);
        for (const row of table.tableRows) {
            let gridColumn = row.gridBefore ?? 0;
            for (const cell of row.tableCells) {
                const span = Math.max(0, cell.columnSpan ?? 1);
                const width = cell.size?.width;
                const cellWidth = width?.u === NumberUnitType.PERCENT ? preferredWidth * width.v / 100
                    // Imported pct values retain the source fiftieth-percent
                    // value in the same pixel conversion used for dxa widths.
                    : cell.tcWidthType === 'pct' ? preferredWidth * (width?.v ?? 0) * 15 / 5000 : width?.v ?? 0;
                if (Number.isFinite(cellWidth) && cellWidth > 0 && span > 0) {
                    const end = Math.min(widths.length, gridColumn + span);
                    const missing = widths.slice(gridColumn, end).filter((value) => value === 0).length;
                    const known = widths.slice(gridColumn, end).reduce((sum, value) => sum + value, 0);
                    const remaining = cellWidth - known;
                    if (missing > 0 && remaining > 0) {
                        for (let column = gridColumn; column < end; column++) {
                            widths[column] ||= remaining / missing;
                        }
                    }
                }
                gridColumn += span;
            }
        }
        const missing = widths.filter((width) => width === 0).length;
        const known = widths.reduce((sum, width) => sum + width, 0);
        const fallback = Math.max(1, preferredWidth - known) / Math.max(1, missing);
        table = {
            ...table,
            tableColumns: table.tableColumns.map((column, index) => ({ ...column, size: { ...column.size, type: TableSizeType.SPECIFIED, width: { ...column.size?.width, v: widths[index] || fallback } } })),
        };
    }
    if (!specified || !table.tableColumns?.length) {
        return table;
    }
    const gridWidth = table.tableColumns.reduce((sum, column) => sum + column.size.width.v, 0);
    if (!Number.isFinite(preferredWidth) || preferredWidth <= 0 || gridWidth <= 0 || Math.abs(preferredWidth - gridWidth) < 0.01) {
        return table;
    }

    const scale = preferredWidth / gridWidth;
    return {
        ...table,
        tableColumns: table.tableColumns.map((column) => ({
            ...column,
            size: {
                ...column.size,
                width: {
                    ...column.size.width,
                    v: column.size.width.v * scale,
                },
            },
        })),
    };
}

function resolveTableBorderDefaults(table: ITable): ITable {
    if (!table.borderDefaults && !table.tableRows.some((row) => row.borderDefaults)) {
        return table;
    }
    const columnCount = table.tableRows.reduce((maximum, row) => Math.max(
        maximum,
        (row.gridBefore ?? 0) + (row.gridAfter ?? 0) + row.tableCells.reduce((sum, cell) => sum + Math.max(0, cell.columnSpan ?? 1), 0)
    ), table.tableColumns.length);
    let changed = false;
    const tableRows = table.tableRows.map((row, rowIndex) => {
        const defaults = { ...table.borderDefaults, ...row.borderDefaults };
        let column = row.gridBefore ?? 0;
        let rowChanged = false;
        const tableCells = row.tableCells.map((cell, cellIndex) => {
            let span = Math.max(0, cell.columnSpan ?? 1);
            if (isCoveredTableCell(cell) && cell.rowSpan === 0) {
                const master = findMergedMasterCell(table, rowIndex, cellIndex);
                if (master && master.row < rowIndex) {
                    span = Math.max(1, table.tableRows[master.row].tableCells[master.col].columnSpan ?? 1);
                }
            }
            const start = column;
            column += span;
            if (isCoveredTableCell(cell) || (cell.borderTop && cell.borderBottom && cell.borderLeft && cell.borderRight)) {
                return cell;
            }
            const borders = {
                borderTop: rowIndex === 0 ? defaults.top : defaults.insideHorizontal,
                borderBottom: rowIndex + 1 === table.tableRows.length ? defaults.bottom : defaults.insideHorizontal,
                borderLeft: start === 0 ? defaults.left : defaults.insideVertical,
                borderRight: column >= columnCount ? defaults.right : defaults.insideVertical,
            };
            let resolved = cell;
            for (const key of ['borderTop', 'borderBottom', 'borderLeft', 'borderRight'] as const) {
                const border = borders[key];
                if (cell[key] || !border) {
                    continue;
                }
                let value: ITableCellBorder = border;
                if (key === 'borderTop' && rowIndex > 0) {
                    value = { ...border, tableTopBorder: defaults.top ?? { color: border.color, width: { v: 0 } } };
                } else if (key === 'borderBottom' && rowIndex + 1 < table.tableRows.length) {
                    value = { ...border, tableBottomBorder: defaults.bottom ?? { color: border.color, width: { v: 0 } } };
                }
                resolved = { ...resolved, [key]: value };
            }
            rowChanged ||= resolved !== cell;
            return resolved;
        });
        changed ||= rowChanged;
        return rowChanged ? { ...row, tableCells } : row;
    });
    return changed ? { ...table, tableRows } : table;
}

export function getTableLeft(
    pageWidth: number,
    tableWidth: number,
    align: TableAlignmentType,
    indent: INumberUnit = { v: 0 },
    allowMarginOverflow = false
) {
    switch (align) {
        case TableAlignmentType.START: {
            return indent.v;
        }
        case TableAlignmentType.END: {
            return allowMarginOverflow ? pageWidth - tableWidth : Math.max(0, pageWidth - tableWidth);
        }
        case TableAlignmentType.CENTER: {
            return allowMarginOverflow ? (pageWidth - tableWidth) / 2 : Math.max(0, (pageWidth - tableWidth) / 2);
        }
        default: {
            throw new Error('Unknown table alignment type');
        }
    }
}

export function getNullTableSkeleton(
    st: number,
    ed: number,
    table: ITable
): IDocumentSkeletonTable {
    return {
        rows: [],
        width: 0,
        height: 0,
        top: 0,
        left: 0,
        st,
        ed,
        tableId: table.tableId,
        tableSource: table,
    };
}

function _getNullTableRowSkeleton(
    st: number,
    ed: number,
    index: number,
    rowSource: ITableRow,
    isRepeatRow = false,
    parent?: IDocumentSkeletonTable
): IDocumentSkeletonRow {
    return {
        cells: [],
        index,
        height: 0,
        top: 0,
        st,
        ed,
        parent,
        rowSource,
        isRepeatRow,
    };
}

export function getTableSliceId(tableId: string, sliceIndex: number) {
    return `${tableId}#-#${sliceIndex}`;
}

export function getTableIdAndSliceIndex(tableSliceId: string) {
    if (!tableSliceId.includes('#-#')) {
        return {
            tableId: tableSliceId,
            sliceIndex: 0,
        };
    }

    const [tableId, sliceIndex] = tableSliceId.split('#-#');
    return {
        tableId,
        sliceIndex: Number(sliceIndex),
    };
}
