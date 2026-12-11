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

import type { IDocumentData, IDocumentNote, ITable } from '@univerjs/core';
import {
    BooleanNumber,
    CustomRangeType,
    DataStreamTreeTokenType,
    DocumentDataModel,
    DocumentFlavor,
    LocaleService,
    LocaleType,
    ObjectRelativeFromH,
    ObjectRelativeFromV,
    SpacingRule,
    TableAlignmentType,
    TableLayoutType,
    TableRowHeightRule,
    TableSizeType,
    TableTextWrapType,
    Univer,
} from '@univerjs/core';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { IDocumentSkeletonPage } from '../../../../basics/i-document-skeleton-cached';
import { DocumentViewModel } from '../../view-model/document-view-model';
import { DocumentSkeleton } from '../doc-skeleton';
import { FontCache } from '../shaping-engine/font-cache';

const T = DataStreamTreeTokenType;
const P = T.PARAGRAPH;

function normalize(value: unknown, seen = new Set<unknown>()): unknown {
    if (value == null || typeof value !== 'object') {
        return typeof value === 'number' && Object.is(value, -0) ? 0 : value;
    }
    if (seen.has(value)) {
        return '[cycle]';
    }
    seen.add(value);
    try {
        if (value instanceof Map) {
            return [...value.entries()].map(([key, entry]) => [key, normalize(entry, seen)]);
        }
        if (Array.isArray(value)) {
            return value.map((entry) => normalize(entry, seen));
        }
        return Object.fromEntries(Object.entries(value).filter(([key]) => key !== 'parent').map(([key, entry]) => [key, normalize(entry, seen)]));
    } finally {
        seen.delete(value);
    }
}

/**
 * A paragraph, a table of `rows` rows of `lines` lines each, and text after it; with `borders`, the paragraphs before and
 * after the table have the same borders.
 */
function document(rows: number, lines: (row: number) => number, after: number, borders = false): IDocumentData {
    const margin = { start: { v: 4 }, end: { v: 4 }, top: { v: 0 }, bottom: { v: 0 } };
    const border = { color: { rgb: '#000000' }, width: { v: 1 }, dashStyle: 1 };
    const paragraphBorder = { color: { rgb: '#A19267' }, width: 0.5, padding: 1, dashStyle: 1 };
    const table = `${T.TABLE_START}${Array.from({ length: rows }, (_, row) =>
        `${T.TABLE_ROW_START}${T.TABLE_CELL_START}${Array.from({ length: lines(row) }, (_, line) => `r${row}l${line}${P}`).join('')}${T.SECTION_BREAK}${T.TABLE_CELL_END}${T.TABLE_ROW_END}`).join('')}${T.TABLE_END}`;
    const before = `Before${P}`;
    const text = Array.from({ length: after }, (_, line) => `line ${line} of the text${P}`).join('');
    const dataStream = `${before}${table}After${P}${text}${T.SECTION_BREAK}`;
    return {
        id: 'anchor-publication',
        body: {
            dataStream,
            paragraphs: Array.from(dataStream).flatMap((token, startIndex) => token === P
                ? [{
                    startIndex,
                    paragraphId: `p-${startIndex}`,
                    paragraphStyle: {
                        lineSpacing: 16,
                        spacingRule: SpacingRule.EXACT,
                        snapToGrid: BooleanNumber.FALSE,
                        ...(borders && (startIndex === before.length - 1 || startIndex === before.length + table.length + 'After'.length)
                            ? { borderTop: paragraphBorder, borderBottom: paragraphBorder, borderLeft: paragraphBorder, borderRight: paragraphBorder }
                            : {}),
                    },
                }]
                : []),
            sectionBreaks: Array.from(dataStream).flatMap((token, startIndex) => token === T.SECTION_BREAK ? [{ startIndex, sectionId: `s-${startIndex}` }] : []),
            tables: [{ tableId: 't', startIndex: before.length, endIndex: before.length + table.length }],
        },
        tableSource: {
            t: {
                tableId: 't',
                align: TableAlignmentType.START,
                indent: { v: 0 },
                textWrap: TableTextWrapType.NONE,
                position: { positionH: { relativeFrom: ObjectRelativeFromH.PAGE }, positionV: { relativeFrom: ObjectRelativeFromV.PAGE } },
                dist: { distT: 0, distB: 0, distL: 0, distR: 0 },
                size: { type: TableSizeType.SPECIFIED, width: { v: 300 } },
                layout: TableLayoutType.FIXED,
                cellMargin: margin,
                tableColumns: [{ size: { type: TableSizeType.SPECIFIED, width: { v: 300 } } }],
                tableRows: Array.from({ length: rows }, () => ({
                    cantSplit: BooleanNumber.FALSE,
                    trHeight: { hRule: TableRowHeightRule.AUTO, val: { v: 0 } },
                    tableCells: [{ margin, borderTop: border, borderBottom: border, borderLeft: border, borderRight: border }],
                })),
            } as unknown as ITable,
        },
        documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, textStyle: { ff: 'Arial', fs: 11 }, pageSize: { width: 400, height: 220 }, marginLeft: 20, marginRight: 20, marginTop: 20, marginBottom: 20 },
    };
}

function insert(snapshot: IDocumentData, offset: number, text: string) {
    const next = structuredClone(snapshot);
    const body = next.body!;
    body.dataStream = `${body.dataStream.slice(0, offset)}${text}${body.dataStream.slice(offset)}`;
    for (const item of [...body.paragraphs!, ...body.sectionBreaks!]) {
        if (item.startIndex >= offset) {
            item.startIndex += text.length;
        }
    }
    for (const range of body.customRanges ?? []) {
        if (range.startIndex >= offset) {
            range.startIndex += text.length;
            range.endIndex += text.length;
        }
    }
    for (const table of body.tables ?? []) {
        if (table.startIndex >= offset) {
            table.startIndex += text.length;
        }
        if (table.endIndex > offset) {
            table.endIndex += text.length;
        }
    }
    return { next, invalidation: { oldStart: offset, oldEnd: offset, newEnd: offset + text.length } };
}

/** The document with a reference to a note of two lines after each of the texts `at`. */
function withNotes(snapshot: IDocumentData, at: string[]): IDocumentData {
    let next = snapshot;
    for (const [index, text] of at.entries()) {
        const offset = next.body!.dataStream.indexOf(text) + text.length;
        next = insert(next, offset, '\uFFFC').next;
        next.body!.customRanges = [
            ...(next.body!.customRanges ?? []),
            { rangeId: `reference-${index}`, rangeType: CustomRangeType.FOOTNOTE, startIndex: offset, endIndex: offset, wholeEntity: true, properties: { noteId: `note-${index}` } },
        ];
        const noteStream = `Nota ${index}${P}seconda riga${P}${T.SECTION_BREAK}`;
        next.notes = {
            ...next.notes,
            [`note-${index}`]: {
                type: 'footnote',
                noteId: `note-${index}`,
                body: {
                    dataStream: noteStream,
                    paragraphs: [...noteStream.matchAll(/\r/g)].map((match, k) => ({ paragraphId: `n-${index}-${k}`, startIndex: match.index!, paragraphStyle: snapshot.body!.paragraphs![0].paragraphStyle })),
                    sectionBreaks: [{ sectionId: `note-section-${index}`, startIndex: noteStream.length - 1 }],
                },
            } as IDocumentNote,
        };
    }
    return next;
}

/** Whether nothing under a note's page leads back to another page or skeleton than its own (note-copies.spec.ts). */
function selfContained(note: { page: IDocumentSkeletonPage }): boolean {
    const inside = new Set<object>([note]);
    const stack: unknown[] = [note.page];
    while (stack.length > 0) {
        const value = stack.pop();
        if (value == null || typeof value !== 'object' || inside.has(value)) {
            continue;
        }
        inside.add(value);
        const items = value instanceof Map ? [...value.values()] : Object.entries(value as Record<string, unknown>).filter(([key]) => key !== 'parent').map(([, item]) => item);
        stack.push(...items);
    }
    for (const value of inside) {
        const parent = (value as { parent?: object }).parent;
        if (value !== note && parent != null && !inside.has(parent)) {
            return false;
        }
    }
    return true;
}

describe('the page of the caret published before the layout of an edit ends', () => {
    let univer: Univer;
    let locale: LocaleService;
    beforeEach(() => {
        Reflect.set(FontCache, '_context', null);
        FontCache.invalidateMetrics(() => true);
        vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
            font: '',
            measureText(this: CanvasRenderingContext2D, value: string) {
                return { width: value.length * 4, fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2, actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2 };
            },
        } as unknown as CanvasRenderingContext2D);
        univer = new Univer();
        locale = univer.__getInjector().get(LocaleService);
        locale.setLocale(LocaleType.EN_US);
    });
    afterEach(() => {
        univer.dispose();
        vi.restoreAllMocks();
    });

    for (const [name, lines, edited, notes, rows, borders] of [
        ['a row that goes on to the next page', (row: number) => (row === 1 ? 15 : 3), 'r1l12', [], 12, false],
        ['rows of the table on several pages', (_row: number) => 15, 'r5l3', [], 12, false],
        ['rows of the table on several pages, with notes', (_row: number) => 15, 'r5l3', ['r4l13', 'r5l1', 'r5l9', 'r6l2'], 12, false],
        // The paragraph after the table has the borders of the one before it, pages before: as one box, it takes no top
        // border (updateParagraphBorders), and a page of the table alone between them holds no line that parts them.
        ['the last row of a table on whole pages between paragraphs of the same borders', (row: number) => (row === 1 ? 30 : 2), 'r2l0', [], 3, true],
    ] as const) {
        for (const isolate of [false, true]) {
            it(`are the pages calculate() lays out, offsets and all, for an edit in ${name} (${isolate ? 'isolated' : 'shared'} publications)`, () => {
                // A row that goes on to the next page has its offsets on the page it begins on, and the caret on the page
                // its text goes on to: the page before the caret's, of the layout before, showed the row before the edit.
                const snapshot = withNotes(document(rows, lines, 120, borders), [...notes]);
                const skeleton = DocumentSkeleton.create(new DocumentViewModel(new DocumentDataModel(structuredClone(snapshot))), locale, { isolateIncrementalPublications: isolate });
                skeleton.calculate();
                // the pages of the layout before: a publication of the layout of the edit never writes on them
                const reference = [...skeleton.getSkeletonData()!.pages];
                const untouched = reference.map((page) => JSON.stringify(normalize(page)));
                const offset = snapshot.body!.dataStream.indexOf(edited);
                const { next, invalidation } = insert(snapshot, offset, 'xyz ');
                skeleton.getViewModel().reset(new DocumentDataModel(structuredClone(next)));
                const generation = skeleton.startIncrementalLayout({ reason: 'edit', anchor: offset, priorityAnchor: offset + 4, invalidation, reuseUnaffectedTail: !isolate });
                let progress = skeleton.stepIncrementalLayout(generation, 0, 1);
                for (let slice = 0; slice < 10_000 && !progress.didPublishAnchor && !progress.complete; slice++) {
                    progress = skeleton.stepIncrementalLayout(generation, 0, 1);
                }
                expect(progress.complete).toBe(false);
                // only the pages after the edit that the layout of the edit met and took as its own are shifted to the
                // offsets of the edited document (_tryConvergeAtCleanStart): every other page is as it was
                const own = new Set((skeleton as unknown as { _activeLayout: { ctx: { skeleton: { pages: unknown[] } } } })._activeLayout.ctx.skeleton.pages);
                expect(reference.filter((page, index) => (page.ed < offset || !own.has(page)) && JSON.stringify(normalize(page)) !== untouched[index])).toEqual([]);
                // the Worker publishes the page of the caret while the table that holds it is laid out
                const building = (skeleton as unknown as { _activeLayout: { cleanStart?: { pendingRowBuild: unknown } } | null })._activeLayout?.cleanStart?.pendingRowBuild != null;
                if (!borders) {
                    expect(building).toBe(!isolate && name.startsWith('rows of the table on several pages'));
                }
                const shown = skeleton.getSkeletonData()!.pages;
                const fresh = DocumentSkeleton.create(new DocumentViewModel(new DocumentDataModel(structuredClone(next))), locale);
                fresh.calculate();
                const pages = fresh.getSkeletonData()!.pages;
                const caret = pages.findIndex((page) => [...page.skeTables.values()].some((table) => table.rows.some((row) => row.cells.some((cell) =>
                    cell.sections.some((section) => section.columns.some((column) => column.lines.some((line) => line.st <= offset + 4 && offset + 4 <= line.ed)))))));
                expect(caret).toBeGreaterThan(0);
                // every page shown up to the caret's that is not a placeholder
                const compared = shown.slice(0, caret + 1).map((page, index) => [page, index] as const).filter(([page]) => !page.isLayoutPlaceholder);
                expect(compared.length).toBeGreaterThan(0);
                for (const [page, index] of compared) {
                    expect(normalize(page)).toEqual(normalize(pages[index]));
                    // the notes of a published page are its own: nothing in them leads to the copy of the layout the
                    // page was laid out on
                    for (const note of page.notes ?? []) {
                        expect(note.parent).toBe(page);
                        expect(note.page.parent).toBe(note);
                        expect(selfContained(note)).toBe(true);
                    }
                }
                if (notes.length > 0) {
                    expect(compared.some(([page]) => (page.notes?.length ?? 0) > 0)).toBe(true);
                }
                if (borders) {
                    // the paragraph after the table is on the page of the caret, after a page of the table alone
                    const after = snapshot.body!.dataStream.indexOf('After') + 4;
                    const lineOf = (page: typeof pages[number]) => page.sections.flatMap((section) => section.columns.flatMap((column) => column.lines));
                    const afterLine = lineOf(pages[caret]).find((line) => line.st <= after && after <= line.ed);
                    expect(afterLine).toBeDefined();
                    expect(lineOf(pages[caret - 1])).toEqual([]);
                    expect(afterLine!.borderTop).toBeUndefined();
                    expect(afterLine!.paragraphBorders).toBeDefined();
                }
                skeleton.dispose();
                fresh.dispose();
            });
        }
    }
});
