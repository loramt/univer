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

/**
 * The echo of a character typed or deleted in a table cell: the cell laid out again with the code of the layout, and
 * shown in place of the cell of the page while the layout of the edit runs, when it takes the same room.
 *
 * A key in a cell of a long table waits for the layout of the whole table from the page where it starts (hundreds of
 * milliseconds on the Mosaico), and each key starts it again: the echo draws the character in the frame after the key.
 * It is only a drawing: the model, the Worker and calculate() do not see it, and the layout of the edit replaces the
 * page when it publishes it. The echo is accepted only when every line of the cell other than those of the edited
 * paragraph comes out as the page shows it (so the context of the cell was reproduced) and the edited paragraph keeps
 * the number, the places and the heights of its lines on every page the cell crosses.
 */

import type {
    IDocumentSkeletonDivide,
    IDocumentSkeletonGlyph,
    IDocumentSkeletonLine,
    IDocumentSkeletonPage,
    IDocumentSkeletonRow,
    IDocumentSkeletonTable,
} from '../../../basics/i-document-skeleton-cached';
import { GlyphType } from '../../../basics/i-document-skeleton-cached';

/** A cell of a table of the body as a page shows it: its part on that page. */
export interface ITextEchoCellFragment {
    pageIndex: number;
    table: IDocumentSkeletonTable;
    row: IDocumentSkeletonRow;
    column: number;
    cell: IDocumentSkeletonPage;
}

export function isTextEchoPlaceholder(page: IDocumentSkeletonPage | undefined): boolean {
    return page == null || page.isLayoutPlaceholder === true || page.isMaterializationPlaceholder === true;
}

function eachLine(page: IDocumentSkeletonPage, visit: (line: IDocumentSkeletonLine) => boolean | void): boolean {
    for (const section of page.sections) {
        for (const column of section.columns) {
            for (const line of column.lines) {
                if (visit(line) === true) {
                    return true;
                }
            }
        }
    }
    return false;
}

function holdsOffset(cell: IDocumentSkeletonPage, offset: number): boolean {
    return eachLine(cell, (line) => line.st <= offset && offset <= line.ed);
}

function tableKey(table: IDocumentSkeletonTable): string {
    return table.tableId.split('#-#')[0];
}

/**
 * The parts of the cell of a table of the body (not nested in another cell) whose lines hold `offset`, on the pages
 * that show it, in page order; null when the offset is not in such a cell or a page that shows the cell is not laid out.
 */
export function findTextEchoCell(pages: readonly IDocumentSkeletonPage[], offset: number): ITextEchoCellFragment[] | null {
    let hit: ITextEchoCellFragment | null = null;
    for (let pageIndex = 0; pageIndex < pages.length && hit == null; pageIndex++) {
        const page = pages[pageIndex];
        if (isTextEchoPlaceholder(page)) {
            continue;
        }
        for (const table of page.skeTables.values()) {
            if (table.st > offset || table.ed < offset) {
                continue;
            }
            for (const row of table.rows) {
                if (row.st > offset || row.ed < offset) {
                    continue;
                }
                const column = row.cells.findIndex((cell) => cell != null && holdsOffset(cell, offset));
                if (column >= 0) {
                    hit = { pageIndex, table, row, column, cell: row.cells[column] };
                    break;
                }
            }
            if (hit != null) {
                break;
            }
        }
    }
    if (hit == null) {
        return null;
    }
    const key = tableKey(hit.table);
    const fragments: ITextEchoCellFragment[] = [];
    // the parts of the cell are on consecutive pages around the one found
    const collect = (pageIndex: number): boolean => {
        const page = pages[pageIndex];
        if (page == null) {
            return false;
        }
        for (const table of page.skeTables.values()) {
            if (tableKey(table) !== key) {
                continue;
            }
            const row = table.rows.find((candidate) => candidate.st === hit!.row.st && candidate.index === hit!.row.index);
            if (row == null) {
                continue;
            }
            if (isTextEchoPlaceholder(page)) {
                fragments.length = 0;
                return false;
            }
            const cell = row.cells[hit!.column];
            if (cell == null) {
                return false;
            }
            fragments.push({ pageIndex, table, row, column: hit!.column, cell });
            return true;
        }
        return false;
    };
    let first = hit.pageIndex;
    while (first > 0 && pages[first - 1] != null && !isTextEchoPlaceholder(pages[first - 1]) &&
        [...pages[first - 1].skeTables.values()].some((table) => tableKey(table) === key &&
            table.rows.some((row) => row.st === hit!.row.st && row.index === hit!.row.index))) {
        first--;
    }
    for (let pageIndex = first; collect(pageIndex); pageIndex++) {
        // every page that shows a part of the row
    }
    if (fragments.length === 0 || !fragments.some((fragment) => fragment.cell === hit!.cell)) {
        return null;
    }
    // a part on a page that is not laid out is missing: the cell laid out again then has other lines in its first or
    // its last part, and compareTextEchoCell refuses it
    return fragments;
}

/** The glyph of the cell at `offset`, with its line, or null. */
export function findTextEchoGlyph(cell: IDocumentSkeletonPage, offset: number): { glyph: IDocumentSkeletonGlyph; line: IDocumentSkeletonLine } | null {
    let found: { glyph: IDocumentSkeletonGlyph; line: IDocumentSkeletonLine } | null = null;
    eachLine(cell, (line) => {
        if (line.st > offset || line.ed < offset) {
            return false;
        }
        for (const divide of line.divides) {
            let at = divide.st;
            for (const glyph of divide.glyphGroup) {
                if (at === offset && glyph.count > 0) {
                    found = { glyph, line };
                    return true;
                }
                at += glyph.count;
            }
        }
        return false;
    });
    return found;
}

const LINE_GEOMETRY = [
    'top',
    'lineHeight',
    'contentHeight',
    'asc',
    'dsc',
    'paddingTop',
    'paddingBottom',
    'marginTop',
    'marginBottom',
    'spaceBelowApply',
] as const;

/** The labels of a line (a list's number or bullet): what the text of the paragraph does not hold. */
function labels(line: IDocumentSkeletonLine): string {
    return JSON.stringify(line.divides.flatMap((divide) => divide.glyphGroup
        .filter((glyph) => glyph.glyphType === GlyphType.LIST)
        .map((glyph) => [glyph.content, Math.round(glyph.left * 1e6), Math.round(glyph.width * 1e6)])));
}

/** The labels of the list paragraphs of a page or a part of a cell (by the offset of their end) as it shows them. */
export function listLabels(page: IDocumentSkeletonPage, shift: (offset: number) => number, into: Map<number, string>): void {
    eachLine(page, (line) => {
        const label = line.divides[0]?.glyphGroup.find((glyph) => glyph.glyphType === GlyphType.LIST);
        if (label != null && line.paragraphStart) {
            into.set(shift(line.paragraphIndex), label.content);
        }
    });
}

const close = (a: number | undefined, b: number | undefined) =>
    a === b || (a != null && b != null && Math.abs(a - b) < 1e-6);

function sameDivides(before: IDocumentSkeletonDivide[], after: IDocumentSkeletonDivide[], shift: (offset: number) => number): boolean {
    if (before.length !== after.length) {
        return false;
    }
    for (let index = 0; index < before.length; index++) {
        const a = before[index];
        const b = after[index];
        if (!close(a.left, b.left) || !close(a.width, b.width) || !close(a.paddingLeft, b.paddingLeft) ||
            a.glyphGroup.length !== b.glyphGroup.length) {
            return false;
        }
        if (a.glyphGroup.length > 0 && (shift(a.st) !== b.st || shift(a.ed) !== b.ed)) {
            return false;
        }
        for (let glyphIndex = 0; glyphIndex < a.glyphGroup.length; glyphIndex++) {
            const x = a.glyphGroup[glyphIndex];
            const y = b.glyphGroup[glyphIndex];
            if (x.content !== y.content || x.count !== y.count || x.streamType !== y.streamType ||
                !close(x.left, y.left) || !close(x.width, y.width) || !close(x.xOffset, y.xOffset)) {
                return false;
            }
        }
    }
    return true;
}

/**
 * Whether the cell laid out again (`after`, the offsets of the document after the edit) shows every line the page
 * shows (`before`) where it is, and the edited paragraph in the same room: why not, or null when it does.
 */
export function compareTextEchoCell(
    before: readonly IDocumentSkeletonPage[],
    after: readonly IDocumentSkeletonPage[],
    edited: { before: number; after: number },
    shift: (offset: number) => number
): string | null {
    if (before.length !== after.length) {
        return `parts ${before.length} → ${after.length}`;
    }
    for (let part = 0; part < before.length; part++) {
        const a = before[part];
        const b = after[part];
        if (a.sections.length !== b.sections.length) {
            return 'sections';
        }
        for (let sectionIndex = 0; sectionIndex < a.sections.length; sectionIndex++) {
            const x = a.sections[sectionIndex];
            const y = b.sections[sectionIndex];
            if (!close(x.top, y.top) || x.columns.length !== y.columns.length) {
                return 'section place';
            }
            for (let columnIndex = 0; columnIndex < x.columns.length; columnIndex++) {
                const p = x.columns[columnIndex];
                const q = y.columns[columnIndex];
                if (!close(p.left, q.left) || !close(p.width, q.width) || p.lines.length !== q.lines.length) {
                    return `lines ${p.lines.length} → ${q.lines.length}`;
                }
                for (let lineIndex = 0; lineIndex < p.lines.length; lineIndex++) {
                    const l = p.lines[lineIndex];
                    const m = q.lines[lineIndex];
                    for (const key of LINE_GEOMETRY) {
                        if (!close(l[key], m[key])) {
                            return `line ${key}`;
                        }
                    }
                    const wasEdited = l.paragraphIndex === edited.before;
                    if (wasEdited !== (m.paragraphIndex === edited.after)) {
                        return 'paragraph of a line';
                    }
                    if ((l.bullet?.symbol ?? null) !== (m.bullet?.symbol ?? null) || labels(l) !== labels(m)) {
                        return 'bullet';
                    }
                    if (wasEdited) {
                        continue;
                    }
                    if (shift(l.st) !== m.st || shift(l.ed) !== m.ed || shift(l.paragraphIndex) !== m.paragraphIndex ||
                        !close(l.width, m.width) || !sameDivides(l.divides, m.divides, shift)) {
                        return 'another line';
                    }
                }
            }
        }
    }
    return null;
}

/**
 * Moves by `delta` the offsets of a page from `at` on, as the document after an edit at `at` has them: what starts
 * after `at` moves, what ends at or after it grows or shrinks.
 */
export function shiftTextEchoOffsets(page: IDocumentSkeletonPage, at: number, delta: number): void {
    const start = (value: { st: number; ed: number }) => {
        if (value.st > at) {
            value.st += delta;
        }
        if (value.ed >= at) {
            value.ed += delta;
        }
    };
    const flow = (flowPage: IDocumentSkeletonPage) => {
        start(flowPage);
        for (const section of flowPage.sections) {
            start(section);
            for (const column of section.columns) {
                start(column);
                for (const line of column.lines) {
                    const moves = line.paragraphIndex >= at;
                    start(line);
                    if (moves) {
                        line.paragraphIndex += delta;
                        if (line.bullet != null) {
                            line.bullet.startIndexItem += delta;
                        }
                    }
                    for (const divide of line.divides) {
                        if (divide.glyphGroup.length > 0) {
                            start(divide);
                        }
                    }
                }
            }
        }
        for (const table of flowPage.skeTables.values()) {
            start(table);
            for (const row of table.rows) {
                start(row);
                for (const cell of row.cells) {
                    if (cell != null && (cell.st !== 0 || cell.ed !== 0)) {
                        flow(cell);
                    }
                }
            }
        }
        for (const group of flowPage.skeColumnGroups.values()) {
            start(group);
            for (const column of group.columns) {
                start(column);
                if (column.page.st !== 0 || column.page.ed !== 0) {
                    flow(column.page);
                }
            }
        }
    };
    flow(page);
    for (const note of page.notes ?? []) {
        if (note.referenceIndex >= at) {
            note.referenceIndex += delta;
        }
    }
}

/** The lines of a paragraph (by the offset of its end) in a page or a part of a cell, in order. */
export function paragraphLines(page: IDocumentSkeletonPage, paragraphEnd: number): IDocumentSkeletonLine[] {
    const lines: IDocumentSkeletonLine[] = [];
    eachLine(page, (line) => {
        if (line.paragraphIndex === paragraphEnd) {
            lines.push(line);
        }
    });
    return lines;
}

/**
 * Whether the lines of a paragraph laid out again (`after`) take the room of the lines the page shows (`before`): the
 * same number, places and heights, and the same label. Why not, or null when they do.
 */
export function compareTextEchoParagraph(before: IDocumentSkeletonLine[], after: IDocumentSkeletonLine[]): string | null {
    if (before.length === 0 || before.length !== after.length) {
        return `lines ${before.length} → ${after.length}`;
    }
    for (let index = 0; index < before.length; index++) {
        const a = before[index];
        const b = after[index];
        for (const key of LINE_GEOMETRY) {
            if (!close(a[key], b[key])) {
                return `line ${key}`;
            }
        }
        if ((a.bullet?.symbol ?? null) !== (b.bullet?.symbol ?? null) || labels(a) !== labels(b)) {
            return 'bullet';
        }
        if (a.parent != null && b.parent != null && (!close(a.parent.left, b.parent.left) || !close(a.parent.width, b.parent.width))) {
            return 'column';
        }
    }
    return null;
}

/**
 * Gives the lines laid out again the numbers of the lines the page shows where the comparison found them close: the
 * layout of the edit lays the lines whose room does not change at the very numbers it had (the same sums in the same
 * order), while the echo, laid out from another start (the cell, or the paragraph alone), can end a few units in the
 * last place apart (a top of 94.348 against 94.34799999999998). `lines`: the lines of the edited paragraph only, in
 * the same order (compareTextEchoParagraph found them alike).
 */
export function adoptTextEchoParagraphGeometry(before: IDocumentSkeletonLine[], after: IDocumentSkeletonLine[]): void {
    before.forEach((line, index) => {
        const target = after[index];
        for (const key of LINE_GEOMETRY) {
            (target as unknown as Record<string, unknown>)[key] = line[key];
        }
    });
}

/**
 * The same for a cell laid out again (compareTextEchoCell found it alike): the places of its sections and columns,
 * the geometry of every line and, for the lines the edit did not touch, of their divides and glyphs too.
 */
export function adoptTextEchoCellGeometry(
    before: IDocumentSkeletonPage[],
    after: IDocumentSkeletonPage[],
    edited: { before: number; after: number }
): void {
    before.forEach((a, part) => {
        const b = after[part];
        a.sections.forEach((x, sectionIndex) => {
            const y = b.sections[sectionIndex];
            y.top = x.top;
            y.height = x.height;
            x.columns.forEach((p, columnIndex) => {
                const q = y.columns[columnIndex];
                q.left = p.left;
                q.width = p.width;
                q.height = p.height;
                p.lines.forEach((l, lineIndex) => {
                    const m = q.lines[lineIndex];
                    for (const key of LINE_GEOMETRY) {
                        (m as unknown as Record<string, unknown>)[key] = l[key];
                    }
                    if (l.paragraphIndex === edited.before) {
                        return;
                    }
                    m.width = l.width;
                    l.divides.forEach((d, divideIndex) => {
                        const e = m.divides[divideIndex];
                        e.left = d.left;
                        e.width = d.width;
                        e.paddingLeft = d.paddingLeft;
                        d.glyphGroup.forEach((g, glyphIndex) => {
                            const h = e.glyphGroup[glyphIndex];
                            h.left = g.left;
                            h.width = g.width;
                            h.xOffset = g.xOffset;
                        });
                    });
                });
            });
        });
    });
}

/** Puts the lines of a paragraph laid out again in place of its lines in a part of a cell: false when they are apart. */
export function replaceTextEchoParagraph(cell: IDocumentSkeletonPage, paragraphEnd: number, lines: IDocumentSkeletonLine[]): boolean {
    for (const section of cell.sections) {
        for (const column of section.columns) {
            const first = column.lines.findIndex((line) => line.paragraphIndex === paragraphEnd);
            if (first < 0) {
                continue;
            }
            const count = column.lines.filter((line) => line.paragraphIndex === paragraphEnd).length;
            if (count !== lines.length || column.lines.slice(first, first + count).some((line) => line.paragraphIndex !== paragraphEnd)) {
                return false;
            }
            lines.forEach((line, index) => {
                line.parent = column;
                line.lineIndex = column.lines[first + index].lineIndex;
            });
            column.lines.splice(first, count, ...lines);
            return true;
        }
    }
    return false;
}
