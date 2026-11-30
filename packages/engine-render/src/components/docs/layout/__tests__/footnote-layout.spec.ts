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

import type { IDocumentNote } from '@univerjs/core';
import {
    BaselineOffset,
    BooleanNumber,
    CustomRangeType,
    DataStreamTreeTokenType,
    DocStyleType,
    DocumentFlavor,
} from '@univerjs/core';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { IDocumentSkeletonPage } from '../../../../basics/i-document-skeleton-cached';
import { DocumentSkeletonPageType, PageLayoutType } from '../../../../basics/i-document-skeleton-cached';
import { Vector2 } from '../../../../basics/vector2';
import { createParagraphLayoutTestBed } from '../block/paragraph/__tests__/create-paragraph-layout-test-bed';
import { DocumentSkeleton } from '../doc-skeleton';
import { hydrateDocumentSkeletonPage, serializeDocumentSkeletonPage } from '../document-layout-page-patch';
import { layoutNoteBody } from '../footnote-layout';
import { resolveNoteReferences } from '../note-numbering';
import { FontCache } from '../shaping-engine/font-cache';

function createNoteTestBed(pageHeight = 600, noteOverrides: Partial<IDocumentNote> = {}, documentFlavor = DocumentFlavor.TRADITIONAL) {
    const dataStream = `${Array.from({ length: 30 }, (_, i) => `Explanation ${i + 1} with enough text to wrap onto another line.\r`).join('')}\n`;
    const paragraphs = [...dataStream.matchAll(/\r/g)].map((match, i) => ({
        paragraphId: `note-paragraph-${i}`,
        startIndex: match.index!,
    }));
    return createParagraphLayoutTestBed('Reference\uFFFC', {
        documentStyle: { documentFlavor, pageSize: { width: 400, height: pageHeight } },
        body: {
            customRanges: [{
                rangeId: 'reference',
                rangeType: CustomRangeType.FOOTNOTE,
                startIndex: 9,
                endIndex: 9,
                wholeEntity: true,
                properties: { noteId: 'note' },
            }],
        },
        noteSettings: { footnote: { numberFormat: 'upperRoman', startNumber: 8 } },
        notes: {
            note: { type: 'footnote' as const, noteId: 'note', body: {
                dataStream,
                paragraphs,
                sectionBreaks: [{ sectionId: 'note-body', startIndex: dataStream.length - 1 }],
            }, ...noteOverrides },
        },
    });
}

function getPageGlyphs(page: IDocumentSkeletonPage) {
    return page.sections.flatMap((section) => section.columns.flatMap((column) =>
        column.lines.flatMap((line) => line.divides.flatMap((divide) => divide.glyphGroup))));
}

describe('footnote body layout', () => {
    beforeEach(() => {
        vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
            font: '',
            measureText(this: CanvasRenderingContext2D, text: string) {
                const size = this.font.match(/([\d.]+)(px|pt)/);
                const points = size ? Number(size[1]) * (size[2] === 'px' ? 0.75 : 1) : 11;
                const scale = points / 11;
                return { width: text.length * 5 * scale, fontBoundingBoxAscent: 8 * scale, fontBoundingBoxDescent: 2 * scale, actualBoundingBoxAscent: 8 * scale, actualBoundingBoxDescent: 2 * scale };
            },
        } as unknown as CanvasRenderingContext2D);
        Reflect.set(FontCache, '_context', null);
        FontCache.invalidateMetrics(() => true);
    });

    afterEach(() => vi.restoreAllMocks());

    it.each([DocumentFlavor.TRADITIONAL, DocumentFlavor.MODERN])('renders explicit body references at their editable offsets in %s documents', (flavor) => {
        const dataStream = 'Heading\r \u0008\u0008Body\r\n';
        const bed = createNoteTestBed(600, {
            body: {
                dataStream,
                paragraphs: [{ startIndex: 7, paragraphId: 'heading' }, { startIndex: 15, paragraphId: 'body' }],
                sectionBreaks: [{ startIndex: 16, sectionId: 'note-section' }],
                customBlocks: [9, 10].map((startIndex) => ({ startIndex, blockId: `marker-${startIndex}`, noteType: 'footnote' })),
                textRuns: [
                    { st: 9, ed: 10, ts: { fs: 8, va: BaselineOffset.SUPERSCRIPT } },
                    { st: 10, ed: 11, ts: { fs: 11, it: BooleanNumber.TRUE } },
                ],
            },
        }, flavor);
        try {
            const pages = layoutNoteBody(bed.ctx, resolveNoteReferences(bed.dataModel.getSnapshot()).get(9)!, bed.sectionBreakConfig, {
                width: 320,
                firstPageHeight: 200,
                continuationPageHeight: 200,
            });
            const glyphs = pages.flatMap(getPageGlyphs);
            expect(glyphs.map((glyph) => glyph.raw).join('')).toBe(dataStream);
            const markers = glyphs.filter((glyph) => glyph.content === 'VIII');
            expect(markers).toHaveLength(2);
            expect(markers[0]).toMatchObject({ raw: '\u0008', count: 1, ts: { fs: 8, va: BaselineOffset.SUPERSCRIPT } });
            expect(markers[1]).toMatchObject({ raw: '\u0008', count: 1, ts: { fs: 11, it: BooleanNumber.TRUE } });
            expect(markers[1].ts?.va).not.toBe(BaselineOffset.SUPERSCRIPT);
        } finally {
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    });

    it('keeps a note that continues after a page break, on the page after its reference', () => {
        // Word continues a note on the next page also when a page break ends the page of its reference. The note fills
        // the rest of that page: the line of the break has no room left there, and goes to the next page with the rest
        // of the note (Word gives it the height of a line of its paragraph), and the text after the break to the page
        // after it.
        const lines = Array.from({ length: 8 }, (_, index) => `Line ${index + 1}\r`).join('');
        const content = `${lines}Reference￼\r\f\rAfter the break`;
        const reference = lines.length + 9;
        const noteStream = `${Array.from({ length: 30 }, (_, i) => `Explanation ${i + 1} with enough text to wrap onto another line.\r`).join('')}\n`;
        const bed = createParagraphLayoutTestBed(content, {
            documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, pageSize: { width: 400, height: 400 } },
            body: {
                dataStream: `${content}\r\n`,
                paragraphs: [...`${content}\r`.matchAll(/\r/g)].map((match, index) => ({ startIndex: match.index!, paragraphId: `p-${index}` })),
                sectionBreaks: [{ sectionId: 'main', startIndex: content.length + 1 }],
                customRanges: [{ rangeId: 'reference', rangeType: CustomRangeType.FOOTNOTE, startIndex: reference, endIndex: reference, wholeEntity: true, properties: { noteId: 'note' } }],
            },
            notes: {
                note: { type: 'footnote' as const, noteId: 'note', body: {
                    dataStream: noteStream,
                    paragraphs: [...noteStream.matchAll(/\r/g)].map((match, index) => ({ paragraphId: `note-${index}`, startIndex: match.index! })),
                    sectionBreaks: [{ sectionId: 'note-section', startIndex: noteStream.length - 1 }],
                } },
            },
        });
        const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
        try {
            skeleton.calculate();
            const pages = skeleton.getSkeletonData()!.pages;
            const fragments = pages.flatMap((page) => page.notes ?? []);
            expect(fragments.length).toBeGreaterThan(1);
            expect(fragments.flatMap((fragment) => getPageGlyphs(fragment.page)).filter((glyph) => glyph.count > 0).map((glyph) => glyph.raw).join('')).toBe(noteStream);
            const reference = pages.findIndex((page) => getPageGlyphs(page).some((glyph) => glyph.raw === 'R'));
            expect(pages[reference + 1].notes?.some((fragment) => fragment.continued)).toBe(true);
            const after = pages.findIndex((page) => getPageGlyphs(page).some((glyph) => glyph.raw === 'A'));
            expect(after).toBe(reference + 2);
        } finally {
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    });

    it.each([13, 14, 15, 16, 17])('keeps a line that opens its page when its notes cannot all start there, instead of opening pages without end (first note of %i lines)', (lines) => {
        // The verifier's B1: content whose notes cannot all start on its page goes to the next page, and content that
        // opens an empty page found the same there, page after page, until the stack overflowed. A line with two
        // references opens the page: the first note fills it, and with 15 lines the first line of the second has no
        // room (without the correction: "Maximum call stack size exceeded").
        const content = 'Reference￼￼';
        const first = `${Array.from({ length: lines }, (_, i) => `Long ${i + 1}\r`).join('')}\n`;
        const second = `${Array.from({ length: 3 }, (_, i) => `Short ${i + 1}\r`).join('')}\n`;
        const note = (noteId: string, dataStream: string) => ({ type: 'footnote' as const, noteId, body: {
            dataStream,
            paragraphs: [...dataStream.matchAll(/\r/g)].map((match, index) => ({ paragraphId: `${noteId}-${index}`, startIndex: match.index! })),
            sectionBreaks: [{ sectionId: `${noteId}-section`, startIndex: dataStream.length - 1 }],
        } });
        const bed = createParagraphLayoutTestBed(content, {
            documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, pageSize: { width: 400, height: 200 } },
            body: {
                customRanges: [9, 10].map((startIndex, index) => ({ rangeId: `reference-${index}`, rangeType: CustomRangeType.FOOTNOTE, startIndex, endIndex: startIndex, wholeEntity: true, properties: { noteId: `note-${index}` } })),
            },
            notes: { 'note-0': note('note-0', first), 'note-1': note('note-1', second) },
        });
        const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
        try {
            expect(() => skeleton.calculate()).not.toThrow();
            const pages = skeleton.getSkeletonData()!.pages;
            expect(pages.length).toBeLessThan(10);
            expect(getPageGlyphs(pages[0]).map((glyph) => glyph.raw).join('')).toContain('Reference');
            const fragments = pages.flatMap((page) => page.notes ?? []);
            const text = (id: string) => fragments.filter((fragment) => fragment.noteId === id)
                .flatMap((fragment) => getPageGlyphs(fragment.page))
                .filter((glyph) => glyph.count > 0)
                .map((glyph) => glyph.raw)
                .join('');
            expect(text('note-0')).toBe(first);
            expect(text('note-1')).toBe(second);
        } finally {
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    });

    it.each([
        { noteParagraphs: 60, lastLine: 'Cell 5￼\r', continued: [false, true] },
        { noteParagraphs: 30, lastLine: 'Cell 6\r', continued: [false] },
    ].flatMap((sample) => [false, true].map((incremental) => ({ ...sample, incremental }))))('ends a row that would fit where its note stops fitting (notes: $noteParagraphs, incremental: $incremental)', ({ noteParagraphs, lastLine, continued, incremental }) => {
        // Word's probe note-continuate: a row that fits on its page holds a reference whose note does not fit below
        // the row. A line goes on the page only while the notes of the lines before it fit: the row ends with the
        // reference line when its note continues on the next page (60 paragraphs), and with the last line that
        // leaves room for the whole note otherwise (30 paragraphs), as Word does with plain paragraphs.
        const T = DataStreamTreeTokenType;
        const cellText = `${Array.from({ length: 16 }, (_, paragraph) => `Cell ${paragraph + 1}${paragraph === 4 ? '￼' : ''}${T.PARAGRAPH}`).join('')}${T.SECTION_BREAK}`;
        const tableStream = `${T.TABLE_START}${T.TABLE_ROW_START}${T.TABLE_CELL_START}${cellText}${T.TABLE_CELL_END}${T.TABLE_ROW_END}${T.TABLE_END}`;
        const dataStream = `${tableStream}\r\n`;
        const noteStream = `${Array.from({ length: noteParagraphs }, (_, i) => `Explanation ${i + 1} with enough text to wrap onto another line.\r`).join('')}\n`;
        const reference = dataStream.indexOf('￼');
        const bed = createParagraphLayoutTestBed('', {
            documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, pageSize: { width: 400, height: 400 } },
            body: {
                dataStream,
                paragraphs: [...dataStream.matchAll(/\r/g)].map((match, index) => ({ startIndex: match.index!, paragraphId: `p-${index}` })),
                sectionBreaks: [{ sectionId: 'main', startIndex: dataStream.length - 1 }],
                tables: [{ tableId: 'table', startIndex: 0, endIndex: tableStream.length }],
                customRanges: [{ rangeId: 'reference', rangeType: CustomRangeType.FOOTNOTE, startIndex: reference, endIndex: reference, wholeEntity: true, properties: { noteId: 'note' } }],
            },
            tableSource: {
                table: {
                    tableId: 'table',
                    align: 0,
                    indent: { v: 0 },
                    textWrap: 0,
                    size: { type: 0, width: { v: 300 } },
                    tableRows: [{ cantSplit: 0, tableCells: [{ size: { type: 0, width: { v: 300 } } }], trHeight: { val: { v: 0 }, hRule: 0 } }],
                    tableColumns: [{ size: { type: 0, width: { v: 300 } } }],
                },
            },
            notes: {
                note: { type: 'footnote' as const, noteId: 'note', body: {
                    dataStream: noteStream,
                    paragraphs: [...noteStream.matchAll(/\r/g)].map((match, index) => ({ paragraphId: `note-${index}`, startIndex: match.index! })),
                    sectionBreaks: [{ sectionId: 'note-section', startIndex: noteStream.length - 1 }],
                } },
            },
        });
        const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
        try {
            if (incremental) {
                const generation = skeleton.startIncrementalLayout();
                let progress = skeleton.stepIncrementalLayout(generation, 0);
                for (let step = 0; step < 20_000 && !progress.complete; step++) {
                    progress = skeleton.stepIncrementalLayout(generation, 0);
                }
                expect(progress).toMatchObject({ complete: true, cancelled: false });
            } else {
                skeleton.calculate();
            }
            const pages = skeleton.getSkeletonData()!.pages;
            const cellText = (page: IDocumentSkeletonPage) => [...page.skeTables.values()]
                .flatMap((table) => table.rows.flatMap((row) => row.cells.flatMap(getPageGlyphs)))
                .filter((glyph) => glyph.count > 0)
                .map((glyph) => glyph.raw)
                .join('');
            expect(pages.length).toBeGreaterThan(1);
            expect(cellText(pages[0]).endsWith(lastLine)).toBe(true);
            expect(cellText(pages[1]).startsWith('Cell')).toBe(true);
            const fragments = pages.flatMap((page) => page.notes ?? []);
            expect(fragments.map((fragment) => fragment.continued)).toEqual(continued);
            expect(fragments.flatMap((fragment) => getPageGlyphs(fragment.page)).filter((glyph) => glyph.count > 0).map((glyph) => glyph.raw).join('')).toBe(noteStream);
        } finally {
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    });

    it.each([true, false])('gives the continuation of a note a page of its own before a paragraph that starts a new page (%s)', (pageBreakBefore) => {
        // The verifier's probe v8-nota-interruzione-b: after a note that continues on the next page, Word starts a
        // paragraph with pageBreakBefore on the page after, and the continuation takes the next page alone, as before a
        // section that starts on a new page; a paragraph without it shares the next page with the continuation.
        const lines = Array.from({ length: 8 }, (_, index) => `Line ${index + 1}\r`).join('');
        const content = `${lines}Reference\uFFFC\rAfter`;
        const reference = lines.length + 9;
        const noteStream = `${Array.from({ length: 30 }, (_, i) => `Explanation ${i + 1} with enough text to wrap onto another line.\r`).join('')}\n`;
        const marks = [...`${content}\r`.matchAll(/\r/g)];
        const bed = createParagraphLayoutTestBed(content, {
            documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, pageSize: { width: 400, height: 400 } },
            body: {
                dataStream: `${content}\r\n`,
                paragraphs: marks.map((match, index) => ({
                    startIndex: match.index!,
                    paragraphId: `p-${index}`,
                    ...(index === marks.length - 1 && pageBreakBefore ? { paragraphStyle: { pageBreakBefore: BooleanNumber.TRUE } } : {}),
                })),
                sectionBreaks: [{ sectionId: 'main', startIndex: content.length + 1 }],
                customRanges: [{ rangeId: 'reference', rangeType: CustomRangeType.FOOTNOTE, startIndex: reference, endIndex: reference, wholeEntity: true, properties: { noteId: 'note' } }],
            },
            notes: {
                note: { type: 'footnote' as const, noteId: 'note', body: {
                    dataStream: noteStream,
                    paragraphs: [...noteStream.matchAll(/\r/g)].map((match, index) => ({ paragraphId: `note-${index}`, startIndex: match.index! })),
                    sectionBreaks: [{ sectionId: 'note-section', startIndex: noteStream.length - 1 }],
                } },
            },
        });
        const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
        try {
            skeleton.calculate();
            const pages = skeleton.getSkeletonData()!.pages;
            const at = (raw: string) => pages.findIndex((page) => getPageGlyphs(page).some((glyph) => glyph.raw === raw));
            const referencePage = at('R');
            expect(pages[referencePage + 1].notes?.some((fragment) => fragment.continued)).toBe(true);
            expect(at('A')).toBe(referencePage + (pageBreakBefore ? 2 : 1));
            if (pageBreakBefore) {
                expect(getPageGlyphs(pages[referencePage + 1]).filter((glyph) => glyph.count > 0)).toEqual([]);
            }
            const noteText = pages.flatMap((page) => page.notes ?? []).flatMap((fragment) => getPageGlyphs(fragment.page)).filter((glyph) => glyph.count > 0).map((glyph) => glyph.raw).join('');
            expect(noteText).toBe(noteStream);
        } finally {
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    });

    it.each([[30, 1], [1, 0]])('moves a line to the next page when a note of its own would start a page later (%s lines)', (firstLines, page) => {
        // The verifier's probe v8m-due-lunghe: Word starts each note on the page of its reference, so a line with two
        // notes, the first longer than the rest of the page, goes to the next page, where it opens the page and the
        // second note starts a page later. With a first note that ends on the page (v8m-due-corta-lunga) both start
        // there, and the line stays.
        const lines = Array.from({ length: 8 }, (_, index) => `Line ${index + 1}\r`).join('');
        const content = `${lines}Reference\uFFFC\uFFFC\rAfter`;
        const reference = lines.length + 9;
        const noteBody = (count: number) => {
            const dataStream = `${Array.from({ length: count }, (_, i) => `Explanation ${i + 1} with enough text to wrap onto another line.\r`).join('')}\n`;
            return {
                dataStream,
                paragraphs: [...dataStream.matchAll(/\r/g)].map((match, index) => ({ paragraphId: `n-${count}-${index}`, startIndex: match.index! })),
                sectionBreaks: [{ sectionId: `note-${count}`, startIndex: dataStream.length - 1 }],
            };
        };
        const bed = createParagraphLayoutTestBed(content, {
            documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, pageSize: { width: 400, height: 400 } },
            body: {
                dataStream: `${content}\r\n`,
                paragraphs: [...`${content}\r`.matchAll(/\r/g)].map((match, index) => ({ startIndex: match.index!, paragraphId: `p-${index}` })),
                sectionBreaks: [{ sectionId: 'main', startIndex: content.length + 1 }],
                customRanges: [
                    { rangeId: 'one', rangeType: CustomRangeType.FOOTNOTE, startIndex: reference, endIndex: reference, wholeEntity: true, properties: { noteId: 'one' } },
                    { rangeId: 'two', rangeType: CustomRangeType.FOOTNOTE, startIndex: reference + 1, endIndex: reference + 1, wholeEntity: true, properties: { noteId: 'two' } },
                ],
            },
            notes: {
                one: { type: 'footnote' as const, noteId: 'one', body: noteBody(firstLines) },
                two: { type: 'footnote' as const, noteId: 'two', body: noteBody(30) },
            },
        });
        const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
        try {
            skeleton.calculate();
            const pages = skeleton.getSkeletonData()!.pages;
            const at = (raw: string) => pages.findIndex((candidate) => getPageGlyphs(candidate).some((glyph) => glyph.raw === raw));
            expect(at('R')).toBe(page);
            // the first note starts on the page of the line, with the line
            expect(pages[page].notes?.some((fragment) => fragment.noteId === 'one' && !fragment.continued)).toBe(true);
            // no text of the notes is lost
            const noteText = pages.flatMap((candidate) => candidate.notes ?? []).flatMap((fragment) => getPageGlyphs(fragment.page)).filter((glyph) => glyph.count > 0).map((glyph) => glyph.raw).join('');
            expect(noteText).toBe(noteBody(firstLines).dataStream + noteBody(30).dataStream);
        } finally {
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    });

    it('splits a row that fits but not with its note, and never leaves its reference line alone at the foot of a page', () => {
        // Word's probes righe-orfane and righe-minime-note: a row of five lines below some paragraphs, with a one-line
        // note referenced in its first line. Where its first lines and the note fit, Word splits the row there, as
        // it does a row taller than the page; where only the reference line would fit with its note, it moves the
        // whole row to the next page, and lays it out there in full.
        const T = DataStreamTreeTokenType;
        const cellText = `${Array.from({ length: 5 }, (_, paragraph) => `Cell ${paragraph + 1}${paragraph === 0 ? '￼' : ''}${T.PARAGRAPH}`).join('')}${T.SECTION_BREAK}`;
        const tableStream = `${T.TABLE_START}${T.TABLE_ROW_START}${T.TABLE_CELL_START}${cellText}${T.TABLE_CELL_END}${T.TABLE_ROW_END}${T.TABLE_END}`;
        const noteStream = 'One line note\r\n';
        const outcomes = new Set<string>();
        for (let before = 26; before <= 36; before++) {
            const prefix = Array.from({ length: before }, (_, index) => `Line ${index}\r`).join('');
            const dataStream = `${prefix}${tableStream}\r\n`;
            const reference = dataStream.indexOf('￼');
            const bed = createParagraphLayoutTestBed('', {
                documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, pageSize: { width: 400, height: 400 } },
                body: {
                    dataStream,
                    paragraphs: [...dataStream.matchAll(/\r/g)].map((match, index) => ({ startIndex: match.index!, paragraphId: `p-${index}` })),
                    sectionBreaks: [{ sectionId: 'main', startIndex: dataStream.length - 1 }],
                    tables: [{ tableId: 'table', startIndex: prefix.length, endIndex: prefix.length + tableStream.length }],
                    customRanges: [{ rangeId: 'reference', rangeType: CustomRangeType.FOOTNOTE, startIndex: reference, endIndex: reference, wholeEntity: true, properties: { noteId: 'note' } }],
                },
                tableSource: {
                    table: {
                        tableId: 'table',
                        align: 0,
                        indent: { v: 0 },
                        textWrap: 0,
                        size: { type: 0, width: { v: 300 } },
                        tableRows: [{ cantSplit: 0, tableCells: [{ size: { type: 0, width: { v: 300 } } }], trHeight: { val: { v: 0 }, hRule: 0 } }],
                        tableColumns: [{ size: { type: 0, width: { v: 300 } } }],
                    },
                },
                notes: { note: { type: 'footnote' as const, noteId: 'note', body: {
                    dataStream: noteStream,
                    paragraphs: [{ paragraphId: 'note-0', startIndex: noteStream.length - 2 }],
                    sectionBreaks: [{ sectionId: 'note-section', startIndex: noteStream.length - 1 }],
                } } },
            });
            const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
            try {
                skeleton.calculate();
                const pages = skeleton.getSkeletonData()!.pages;
                const cellLines = pages.map((page) => [...page.skeTables.values()].flatMap((table) => table.rows.flatMap((row) => row.cells.flatMap((cell) =>
                    cell.sections.flatMap((section) => section.columns.flatMap((column) => column.lines))))).length);
                const first = cellLines.findIndex((count) => count > 0);
                const notePage = pages.findIndex((page) => (page.notes ?? []).some((note) => note.noteId === 'note'));
                // the reference and its note are on the same page, with at least another line of the row
                expect(notePage).toBe(first);
                expect(cellLines[first]).toBeGreaterThanOrEqual(2);
                outcomes.add(cellLines[first] === 5 ? `whole on page ${first + 1}` : 'split');
            } finally {
                bed.viewModel.dispose();
                bed.dataModel.dispose();
            }
        }
        expect(outcomes.has('split')).toBe(true);
        expect([...outcomes].some((outcome) => outcome === 'whole on page 2')).toBe(true);
    });

    it('splits a row whose note reference ends its cell with its only line', () => {
        // probe riga-divisa-nota of the bench: a row of two cells below some paragraphs, the first holding only a line
        // with a note reference, the second many lines. The cell with the reference ends whole in the first part of
        // the row, so the row splits there with its note, as Word does; it went whole to the next page.
        const T = DataStreamTreeTokenType;
        const cell = (text: string) => `${T.TABLE_CELL_START}${text}${T.SECTION_BREAK}${T.TABLE_CELL_END}`;
        const long = Array.from({ length: 30 }, (_, line) => `Long ${line + 1}${T.PARAGRAPH}`).join('');
        const tableStream = `${T.TABLE_START}${T.TABLE_ROW_START}${cell(`Note￼${T.PARAGRAPH}`)}${cell(long)}${T.TABLE_ROW_END}${T.TABLE_END}`;
        const noteStream = 'One line note\r\n';
        const prefix = Array.from({ length: 10 }, (_, index) => `Line ${index}\r`).join('');
        const dataStream = `${prefix}${tableStream}\r\n`;
        const reference = dataStream.indexOf('￼');
        const bed = createParagraphLayoutTestBed('', {
            documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, pageSize: { width: 400, height: 400 } },
            body: {
                dataStream,
                paragraphs: [...dataStream.matchAll(/\r/g)].map((match, index) => ({ startIndex: match.index!, paragraphId: `p-${index}` })),
                sectionBreaks: [...dataStream.matchAll(/\n/g)].map((match, index) => ({ startIndex: match.index!, sectionId: `s-${index}` })),
                tables: [{ tableId: 'table', startIndex: prefix.length, endIndex: prefix.length + tableStream.length }],
                customRanges: [{ rangeId: 'reference', rangeType: CustomRangeType.FOOTNOTE, startIndex: reference, endIndex: reference, wholeEntity: true, properties: { noteId: 'note' } }],
            },
            tableSource: {
                table: {
                    tableId: 'table',
                    align: 0,
                    indent: { v: 0 },
                    textWrap: 0,
                    size: { type: 0, width: { v: 300 } },
                    tableRows: [{ cantSplit: 0, tableCells: [{ size: { type: 0, width: { v: 100 } } }, { size: { type: 0, width: { v: 200 } } }], trHeight: { val: { v: 0 }, hRule: 0 } }],
                    tableColumns: [{ size: { type: 0, width: { v: 100 } } }, { size: { type: 0, width: { v: 200 } } }],
                },
            },
            notes: { note: { type: 'footnote' as const, noteId: 'note', body: {
                dataStream: noteStream,
                paragraphs: [{ paragraphId: 'note-0', startIndex: noteStream.length - 2 }],
                sectionBreaks: [{ sectionId: 'note-section', startIndex: noteStream.length - 1 }],
            } } },
        });
        const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
        try {
            skeleton.calculate();
            const pages = skeleton.getSkeletonData()!.pages;
            const at = (raw: string) => pages.findIndex((candidate) => [...candidate.skeTables.values()].some((table) => table.rows.some((row) =>
                row.cells.some((part) => getPageGlyphs(part).some((glyph) => glyph.raw === raw)))));
            const notePage = pages.findIndex((page) => (page.notes ?? []).some((note) => note.noteId === 'note'));
            // the row starts on the first page, below the paragraphs, with its note, and continues on the next one
            expect(at('N')).toBe(0);
            expect(notePage).toBe(0);
            expect(pages.length).toBeGreaterThan(1);
        } finally {
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    });

    it('splits a row below a paragraph whose note is on the page, in the room the note leaves', () => {
        // probe righe-divise-capoverso of the bench, cases N0-N9: a note referenced in a paragraph before a table whose
        // row is cut by the page. Word splits the row with the room the note leaves; the row, measured again with its
        // note below its whole height, went whole to the next page.
        const T = DataStreamTreeTokenType;
        const cell = (text: string) => `${T.TABLE_CELL_START}${text}${T.SECTION_BREAK}${T.TABLE_CELL_END}`;
        const long = Array.from({ length: 30 }, (_, line) => `Long ${line + 1}${T.PARAGRAPH}`).join('');
        const tableStream = `${T.TABLE_START}${T.TABLE_ROW_START}${cell(`Left${T.PARAGRAPH}`)}${cell(long)}${T.TABLE_ROW_END}${T.TABLE_END}`;
        const noteStream = 'One line note\r\n';
        const prefix = Array.from({ length: 10 }, (_, index) => `Line ${index}${index === 2 ? '￼' : ''}\r`).join('');
        const dataStream = `${prefix}${tableStream}\r\n`;
        const reference = dataStream.indexOf('￼');
        const bed = createParagraphLayoutTestBed('', {
            documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, pageSize: { width: 400, height: 400 } },
            body: {
                dataStream,
                paragraphs: [...dataStream.matchAll(/\r/g)].map((match, index) => ({ startIndex: match.index!, paragraphId: `p-${index}` })),
                sectionBreaks: [...dataStream.matchAll(/\n/g)].map((match, index) => ({ startIndex: match.index!, sectionId: `s-${index}` })),
                tables: [{ tableId: 'table', startIndex: prefix.length, endIndex: prefix.length + tableStream.length }],
                customRanges: [{ rangeId: 'reference', rangeType: CustomRangeType.FOOTNOTE, startIndex: reference, endIndex: reference, wholeEntity: true, properties: { noteId: 'note' } }],
            },
            tableSource: {
                table: {
                    tableId: 'table',
                    align: 0,
                    indent: { v: 0 },
                    textWrap: 0,
                    size: { type: 0, width: { v: 300 } },
                    tableRows: [{ cantSplit: 0, tableCells: [{ size: { type: 0, width: { v: 100 } } }, { size: { type: 0, width: { v: 200 } } }], trHeight: { val: { v: 0 }, hRule: 0 } }],
                    tableColumns: [{ size: { type: 0, width: { v: 100 } } }, { size: { type: 0, width: { v: 200 } } }],
                },
            },
            notes: { note: { type: 'footnote' as const, noteId: 'note', body: {
                dataStream: noteStream,
                paragraphs: [{ paragraphId: 'note-0', startIndex: noteStream.length - 2 }],
                sectionBreaks: [{ sectionId: 'note-section', startIndex: noteStream.length - 1 }],
            } } },
        });
        const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
        try {
            skeleton.calculate();
            const pages = skeleton.getSkeletonData()!.pages;
            const at = (raw: string) => pages.findIndex((candidate) => [...candidate.skeTables.values()].some((table) => table.rows.some((row) =>
                row.cells.some((part) => getPageGlyphs(part).some((glyph) => glyph.raw === raw)))));
            const notePage = pages.findIndex((page) => (page.notes ?? []).some((note) => note.noteId === 'note'));
            // the row starts on the page of the note, below the paragraphs, and continues on the next one
            expect(notePage).toBe(0);
            expect(at('L')).toBe(0);
            expect(pages.length).toBeGreaterThan(1);
        } finally {
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    });

    it('ends the page with the single reference line of a row whose note continues', () => {
        // The verifier's probes v8r-lunga-40 and -44: a table of eight rows, whose third row has a note of 20 lines
        // referenced in its first line, below other content. The note starts below that line and continues on the next
        // page; Word ends the page with the line, and the rest of the row goes to the next page, where the note ends.
        // The row would fit whole with the start of its note, and without the line the note would not start there.
        const T = DataStreamTreeTokenType;
        const cell = (text: string) => `${T.TABLE_CELL_START}${text}${T.SECTION_BREAK}${T.TABLE_CELL_END}`;
        const rows = Array.from({ length: 8 }, (_, row) => `${T.TABLE_ROW_START}${cell(`T${row}${T.PARAGRAPH}`)}${cell(Array.from({ length: 6 }, (_, line) =>
            `R${row}L${line}${row === 2 && line === 0 ? '￼' : ''}${T.PARAGRAPH}`).join(''))}${T.TABLE_ROW_END}`).join('');
        const tableStream = `${T.TABLE_START}${rows}${T.TABLE_END}`;
        const noteStream = `${Array.from({ length: 20 }, (_, index) => `Note line ${index + 1}\r`).join('')}\n`;
        for (let before = 32; before <= 48; before += 2) {
            const prefix = Array.from({ length: before }, (_, index) => `Line ${index}\r`).join('');
            const dataStream = `${prefix}${tableStream}\r\n`;
            const reference = dataStream.indexOf('￼');
            const bed = createParagraphLayoutTestBed('', {
                documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, pageSize: { width: 400, height: 700 } },
                body: {
                    dataStream,
                    paragraphs: [...dataStream.matchAll(/\r/g)].map((match, index) => ({ startIndex: match.index!, paragraphId: `p-${index}` })),
                    sectionBreaks: [...dataStream.matchAll(/\n/g)].map((match, index) => ({ startIndex: match.index!, sectionId: `s-${index}` })),
                    tables: [{ tableId: 'table', startIndex: prefix.length, endIndex: prefix.length + tableStream.length }],
                    customRanges: [{ rangeId: 'reference', rangeType: CustomRangeType.FOOTNOTE, startIndex: reference, endIndex: reference, wholeEntity: true, properties: { noteId: 'note' } }],
                },
                tableSource: {
                    table: {
                        tableId: 'table',
                        align: 0,
                        indent: { v: 0 },
                        textWrap: 0,
                        size: { type: 0, width: { v: 360 } },
                        tableRows: Array.from({ length: 8 }, () => ({ cantSplit: 0, tableCells: [{ size: { type: 0, width: { v: 60 } } }, { size: { type: 0, width: { v: 300 } } }], trHeight: { val: { v: 0 }, hRule: 0 } })),
                        tableColumns: [{ size: { type: 0, width: { v: 60 } } }, { size: { type: 0, width: { v: 300 } } }],
                    },
                },
                notes: { note: { type: 'footnote' as const, noteId: 'note', body: {
                    dataStream: noteStream,
                    paragraphs: [...noteStream.matchAll(/\r/g)].map((match, index) => ({ paragraphId: `note-${index}`, startIndex: match.index! })),
                    sectionBreaks: [{ sectionId: 'note-section', startIndex: noteStream.length - 1 }],
                } } },
            });
            const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
            try {
                skeleton.calculate();
                const pages = skeleton.getSkeletonData()!.pages;
                const linesOf = (page: IDocumentSkeletonPage, row: number) => [...page.skeTables.values()].flatMap((table) => table.rows
                    .filter((item) => item.index === row)
                    .flatMap((item) => item.cells.slice(1).flatMap((part) =>
                        part.sections.flatMap((section) => section.columns.flatMap((column) => column.lines)))));
                const referencePage = pages.findIndex((page) => linesOf(page, 2).some((line) => line.divides.some((divide) =>
                    divide.glyphGroup.some((glyph) => glyph.noteId === 'note'))));
                const notePages = pages.flatMap((page, index) => (page.notes ?? []).some((note) => note.noteId === 'note') ? [index] : []);
                // the note starts below its reference and continues; the page ends with the reference line
                expect(referencePage).toBe(0);
                expect(notePages[0]).toBe(0);
                expect(notePages.length).toBeGreaterThan(1);
                expect(linesOf(pages[0], 2)).toHaveLength(1);
                expect(pages.reduce((sum, page) => sum + linesOf(page, 2).length, 0)).toBe(6);
            } finally {
                bed.viewModel.dispose();
                bed.dataModel.dispose();
            }
        }
    });

    it('moves whole to the next page a row that cannot start below a page of notes', () => {
        // The verifier's probes v8r-prima-40, -terza-40 and -ultima-40: the note of the third row of a table of eight
        // fills what is left of the page, and the next row cannot start there. It was split for that room, and its
        // first line went alone to the next page, the rest to a page more; Word moves the row whole to the next page.
        const T = DataStreamTreeTokenType;
        const cell = (text: string) => `${T.TABLE_CELL_START}${text}${T.SECTION_BREAK}${T.TABLE_CELL_END}`;
        const rows = Array.from({ length: 8 }, (_, row) => `${T.TABLE_ROW_START}${cell(`T${row}${T.PARAGRAPH}`)}${cell(Array.from({ length: 6 }, (_, line) =>
            `R${row}L${line}${row === 2 && line === 0 ? '￼' : ''}${T.PARAGRAPH}`).join(''))}${T.TABLE_ROW_END}`).join('');
        const tableStream = `${T.TABLE_START}${rows}${T.TABLE_END}`;
        const noteStream = `${Array.from({ length: 3 }, (_, index) => `Note line ${index + 1}\r`).join('')}\n`;
        for (let before = 20; before <= 50; before++) {
            const prefix = Array.from({ length: before }, (_, index) => `Line ${index}\r`).join('');
            const dataStream = `${prefix}${tableStream}\r\n`;
            const reference = dataStream.indexOf('￼');
            const bed = createParagraphLayoutTestBed('', {
                documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, pageSize: { width: 400, height: 700 } },
                body: {
                    dataStream,
                    paragraphs: [...dataStream.matchAll(/\r/g)].map((match, index) => ({ startIndex: match.index!, paragraphId: `p-${index}` })),
                    sectionBreaks: [...dataStream.matchAll(/\n/g)].map((match, index) => ({ startIndex: match.index!, sectionId: `s-${index}` })),
                    tables: [{ tableId: 'table', startIndex: prefix.length, endIndex: prefix.length + tableStream.length }],
                    customRanges: [{ rangeId: 'reference', rangeType: CustomRangeType.FOOTNOTE, startIndex: reference, endIndex: reference, wholeEntity: true, properties: { noteId: 'note' } }],
                },
                tableSource: {
                    table: {
                        tableId: 'table',
                        align: 0,
                        indent: { v: 0 },
                        textWrap: 0,
                        size: { type: 0, width: { v: 360 } },
                        tableRows: Array.from({ length: 8 }, () => ({ cantSplit: 0, tableCells: [{ size: { type: 0, width: { v: 60 } } }, { size: { type: 0, width: { v: 300 } } }], trHeight: { val: { v: 0 }, hRule: 0 } })),
                        tableColumns: [{ size: { type: 0, width: { v: 60 } } }, { size: { type: 0, width: { v: 300 } } }],
                    },
                },
                notes: { note: { type: 'footnote' as const, noteId: 'note', body: {
                    dataStream: noteStream,
                    paragraphs: [...noteStream.matchAll(/\r/g)].map((match, index) => ({ paragraphId: `note-${index}`, startIndex: match.index! })),
                    sectionBreaks: [{ sectionId: 'note-section', startIndex: noteStream.length - 1 }],
                } } },
            });
            const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
            try {
                skeleton.calculate();
                const pages = skeleton.getSkeletonData()!.pages;
                // no page but the last holds a single line of the table: a row that cannot start goes on whole
                const tableLines = pages.map((page) => [...page.skeTables.values()].flatMap((table) => table.rows.flatMap((item) => item.cells.slice(1).flatMap((part) =>
                    part.sections.flatMap((section) => section.columns.flatMap((column) => column.lines))))).length);
                tableLines.slice(0, -1).forEach((count) => expect(count === 0 || count > 1).toBe(true));
                expect(tableLines.reduce((sum, count) => sum + count, 0)).toBe(48);
            } finally {
                bed.viewModel.dispose();
                bed.dataModel.dispose();
            }
        }
    });

    it('puts the rest of a row on the page where its long note ends, past the page of the note', () => {
        // The verifier's probes v8m-riga and v8m-annidata (R1 of the eighth check): a row with a reference to a note
        // that fills the whole next page. The page after the note's page held one line of the row and the rest went to
        // a page more; Word puts the whole rest of the row on the page where the note ends.
        const T = DataStreamTreeTokenType;
        const cellText = `${Array.from({ length: 36 }, (_, line) => `Cell ${line + 1}${line === 5 ? '￼' : ''}${T.PARAGRAPH}`).join('')}${T.SECTION_BREAK}`;
        const tableStream = `${T.TABLE_START}${T.TABLE_ROW_START}${T.TABLE_CELL_START}Etichetta${T.PARAGRAPH}${T.SECTION_BREAK}${T.TABLE_CELL_END}${T.TABLE_CELL_START}${cellText}${T.TABLE_CELL_END}${T.TABLE_ROW_END}${T.TABLE_END}`;
        const dataStream = `${tableStream}\r\n`;
        const reference = dataStream.indexOf('￼');
        const noteStream = `${Array.from({ length: 90 }, (_, index) => `Note line ${index + 1}\r`).join('')}\n`;
        const bed = createParagraphLayoutTestBed('', {
            documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, pageSize: { width: 400, height: 500 } },
            body: {
                dataStream,
                paragraphs: [...dataStream.matchAll(/\r/g)].map((match, index) => ({ startIndex: match.index!, paragraphId: `p-${index}` })),
                sectionBreaks: [...dataStream.matchAll(/\n/g)].map((match, index) => ({ startIndex: match.index!, sectionId: `s-${index}` })),
                tables: [{ tableId: 'table', startIndex: 0, endIndex: tableStream.length }],
                customRanges: [{ rangeId: 'reference', rangeType: CustomRangeType.FOOTNOTE, startIndex: reference, endIndex: reference, wholeEntity: true, properties: { noteId: 'note' } }],
            },
            tableSource: {
                table: {
                    tableId: 'table',
                    align: 0,
                    indent: { v: 0 },
                    textWrap: 0,
                    size: { type: 0, width: { v: 360 } },
                    tableRows: [{ cantSplit: 0, tableCells: [{ size: { type: 0, width: { v: 60 } } }, { size: { type: 0, width: { v: 300 } } }], trHeight: { val: { v: 0 }, hRule: 0 } }],
                    tableColumns: [{ size: { type: 0, width: { v: 60 } } }, { size: { type: 0, width: { v: 300 } } }],
                },
            },
            notes: { note: { type: 'footnote' as const, noteId: 'note', body: {
                dataStream: noteStream,
                paragraphs: [...noteStream.matchAll(/\r/g)].map((match, index) => ({ paragraphId: `note-${index}`, startIndex: match.index! })),
                sectionBreaks: [{ sectionId: 'note-section', startIndex: noteStream.length - 1 }],
            } } },
        });
        const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
        try {
            skeleton.calculate();
            const pages = skeleton.getSkeletonData()!.pages;
            const rowLines = pages.map((page) => [...page.skeTables.values()].flatMap((table) => table.rows.flatMap((row) => row.cells.slice(1).flatMap((cell) =>
                cell.sections.flatMap((section) => section.columns.flatMap((column) => column.lines))))).length);
            const notePages = pages.map((page) => (page.notes ?? []).filter((note) => note.noteId === 'note').length);
            // a page holds only the note, and the page after it all the rest of the row: [6, 0, 30], not [6, 0, 1, 29]
            expect(rowLines.some((count, index) => count === 0 && notePages[index] > 0)).toBe(true);
            expect(rowLines.filter((count) => count > 0)).toHaveLength(2);
            expect(rowLines.reduce((sum, count) => sum + count, 0)).toBe(36);
        } finally {
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    });

    it('lays out once the note of a header row that the table repeats on its pages', () => {
        // The verifier's probes v8-intestazione-corpo, -52 and -55 (H1 of the eighth check): Word lays out the note of
        // a repeated header row on the first page of the table only; the copies of the header on the next pages bring
        // no note, which took room at the foot of every page.
        const T = DataStreamTreeTokenType;
        const cell = (text: string) => `${T.TABLE_CELL_START}${text}${T.SECTION_BREAK}${T.TABLE_CELL_END}`;
        const rows = Array.from({ length: 80 }, (_, row) => `${T.TABLE_ROW_START}${cell(row === 0 ? `Intestazione￼${T.PARAGRAPH}` : `Riga ${row}${T.PARAGRAPH}`)}${T.TABLE_ROW_END}`).join('');
        const tableStream = `${T.TABLE_START}${rows}${T.TABLE_END}`;
        const dataStream = `Prima${T.PARAGRAPH}${tableStream}\r\n`;
        const reference = dataStream.indexOf('￼');
        const noteStream = 'Nota dell intestazione\r\n';
        const bed = createParagraphLayoutTestBed('', {
            documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, pageSize: { width: 400, height: 400 } },
            body: {
                dataStream,
                paragraphs: [...dataStream.matchAll(/\r/g)].map((match, index) => ({ startIndex: match.index!, paragraphId: `p-${index}` })),
                sectionBreaks: [...dataStream.matchAll(/\n/g)].map((match, index) => ({ startIndex: match.index!, sectionId: `s-${index}` })),
                tables: [{ tableId: 'table', startIndex: 'Prima\r'.length, endIndex: 'Prima\r'.length + tableStream.length }],
                customRanges: [{ rangeId: 'reference', rangeType: CustomRangeType.FOOTNOTE, startIndex: reference, endIndex: reference, wholeEntity: true, properties: { noteId: 'note' } }],
            },
            tableSource: {
                table: {
                    tableId: 'table',
                    align: 0,
                    indent: { v: 0 },
                    textWrap: 0,
                    size: { type: 0, width: { v: 300 } },
                    tableRows: Array.from({ length: 80 }, (_, row) => ({ cantSplit: 0, repeatHeaderRow: row === 0 ? 1 : 0, tableCells: [{ size: { type: 0, width: { v: 300 } } }], trHeight: { val: { v: 0 }, hRule: 0 } })),
                    tableColumns: [{ size: { type: 0, width: { v: 300 } } }],
                },
            },
            notes: { note: { type: 'footnote' as const, noteId: 'note', body: {
                dataStream: noteStream,
                paragraphs: [{ paragraphId: 'note-0', startIndex: noteStream.length - 2 }],
                sectionBreaks: [{ sectionId: 'note-section', startIndex: noteStream.length - 1 }],
            } } },
        });
        const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
        try {
            skeleton.calculate();
            const pages = skeleton.getSkeletonData()!.pages;
            expect(pages.length).toBeGreaterThan(2);
            // the header is on every page of the table, its note only under the first
            expect(pages.every((page) => [...page.skeTables.values()].some((table) => table.rows[0]?.index === 0))).toBe(true);
            expect(pages.map((page) => (page.notes ?? []).filter((note) => note.noteId === 'note').length)).toEqual(pages.map((_, index) => (index === 0 ? 1 : 0)));
        } finally {
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    });

    it('reserves inherited paragraph after-spacing at the end of a note', () => {
        const bed = createParagraphLayoutTestBed('Reference\uFFFC', {
            documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, defaultParagraphStyle: { spaceBelow: { v: 13 } } },
            styles: {
                Base: { name: 'Base', type: DocStyleType.paragraph, paragraphStyle: { spaceBelow: { v: 17 } } },
                Note: { name: 'Note', type: DocStyleType.paragraph, basedOn: 'Base' },
            },
            body: { customRanges: [{ rangeId: 'ref', rangeType: CustomRangeType.FOOTNOTE, startIndex: 9, endIndex: 9, wholeEntity: true, properties: { noteId: 'note' } }] },
            notes: { note: { noteId: 'note', type: 'footnote', body: { dataStream: 'Note\r\n', paragraphs: [{ startIndex: 4, paragraphId: 'note-p', styleId: 'Note' }], sectionBreaks: [{ startIndex: 5, sectionId: 'note-s' }] } } },
        });
        try {
            const pages = layoutNoteBody(bed.ctx, resolveNoteReferences(bed.dataModel.getSnapshot()).get(9)!, bed.sectionBreakConfig, { width: 320, firstPageHeight: 200, continuationPageHeight: 200 });
            expect(pages).toHaveLength(1);
            const line = pages[0].sections[0].columns[0].lines[0];
            expect(line.spaceBelowApply).toBe(17);
            expect(pages[0].height).toBeCloseTo(line.top + line.lineHeight + 17);
        } finally {
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    });

    it.each([0, 40 / 3])('keeps %s pixels of paragraph after-spacing before the following footnote', (spaceBelow) => {
        const bed = createParagraphLayoutTestBed('\uFFFC\uFFFC', {
            documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, defaultParagraphStyle: { spaceBelow: { v: 0 } } },
            styles: { Note: { name: 'Note', type: DocStyleType.paragraph, paragraphStyle: { spaceBelow: { v: spaceBelow } } } },
            body: { customRanges: [0, 1].map((index) => ({
                rangeType: CustomRangeType.FOOTNOTE,
                rangeId: `ref-${index}`,
                startIndex: index,
                endIndex: index,
                wholeEntity: true,
                properties: { noteId: `note-${index}` },
            })) },
            notes: Object.fromEntries([0, 1].map((index) => [`note-${index}`, {
                type: 'footnote',
                noteId: `note-${index}`,
                body: {
                    dataStream: 'Note\r\n',
                    paragraphs: [{ startIndex: 4, paragraphId: `note-p-${index}`, ...(index === 0 ? { styleId: 'Note' } : {}) }],
                    sectionBreaks: [{ startIndex: 5, sectionId: `note-s-${index}` }],
                },
            }])),
        });
        const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
        const before = JSON.stringify(bed.dataModel.getSnapshot());
        try {
            skeleton.calculate();
            const notes = skeleton.getSkeletonData()!.pages[0].notes!;
            expect(notes).toHaveLength(2);
            const first = notes[0].page.sections[0].columns[0].lines;
            const second = notes[1].page.sections[0].columns[0].lines[0];
            const previous = first[first.length - 1];
            expect(second.top - previous.top - previous.lineHeight).toBeCloseTo(spaceBelow);
            expect(JSON.stringify(bed.dataModel.getSnapshot())).toBe(before);
        } finally {
            skeleton.dispose();
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    });

    it.each([undefined, false, true])('keeps the anchor but respects note-body marker presence: %s', (showBodyReference) => {
        const bed = createNoteTestBed(600, {
            showBodyReference,
            body: {
                dataStream: '19 Literal\r\n',
                paragraphs: [{ paragraphId: 'literal', startIndex: 10 }],
                sectionBreaks: [{ sectionId: 'literal', startIndex: 11 }],
            },
        });
        const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
        try {
            skeleton.calculate();
            const page = skeleton.getSkeletonData()!.pages[0];
            expect(getPageGlyphs(page).some((glyph) => glyph.noteId === 'note' && glyph.content === 'VIII')).toBe(true);
            const fragment = page.notes!.find((note) => note.noteId === 'note')!;
            const text = getPageGlyphs(fragment.page).map((glyph) => glyph.content).join('');
            expect(text.startsWith(showBodyReference === false ? '19 Literal' : 'VIII19 Literal')).toBe(true);
            expect(bed.dataModel.getSnapshot().notes!.note.body.dataStream).toBe('19 Literal\r\n');
        } finally {
            skeleton.dispose();
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    });

    it.each([false, true])('fills the remaining body space with table rows after an earlier footnote (incremental: %s)', (incremental) => {
        const T = DataStreamTreeTokenType;
        const prefix = `Reference\uFFFC\r${'Filler\r'.repeat(7)}`;
        const tableStream = `${T.TABLE_START}${Array.from({ length: 10 }, (_, index) => `${T.TABLE_ROW_START}${T.TABLE_CELL_START}Row ${index}\r\n${T.TABLE_CELL_END}${T.TABLE_ROW_END}`).join('')}${T.TABLE_END}`;
        const dataStream = `${prefix}${tableStream}\rAfter\r\n`;
        const bed = createParagraphLayoutTestBed('', {
            documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, pageSize: { width: 400, height: 160 }, marginTop: 10, marginBottom: 10, marginLeft: 10, marginRight: 10 },
            body: {
                dataStream,
                paragraphs: [...dataStream.matchAll(/\r/g)].filter((match) => match.index !== prefix.length + tableStream.length).map((match, index) => ({ paragraphId: `p-${index}`, startIndex: match.index })),
                sectionBreaks: [...dataStream.matchAll(/\n/g)].map((match, index) => ({ sectionId: `s-${index}`, startIndex: match.index })),
                tables: [{ tableId: 'table', startIndex: prefix.length, endIndex: prefix.length + tableStream.length }],
                customRanges: [{ rangeId: 'ref', rangeType: CustomRangeType.FOOTNOTE, startIndex: 9, endIndex: 9, wholeEntity: true, properties: { noteId: 'note' } }],
            },
            tableSource: { table: {
                tableId: 'table',
                align: 0,
                indent: { v: 0 },
                textWrap: 0,
                size: { type: 0, width: { v: 200 } },
                cellMargin: { top: { v: 0 }, bottom: { v: 0 }, start: { v: 0 }, end: { v: 0 } },
                tableColumns: [{ size: { type: 0, width: { v: 200 } } }],
                tableRows: Array.from({ length: 10 }, () => ({ tableCells: [{}], trHeight: { val: { v: 0 }, hRule: 0 } })),
            } },
            notes: { note: { type: 'footnote' as const, noteId: 'note', body: { dataStream: 'Explanation\r\n', paragraphs: [{ paragraphId: 'note-p', startIndex: 11 }], sectionBreaks: [{ sectionId: 'note-section', startIndex: 12 }] } } },
        });
        const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
        try {
            if (incremental) {
                const generation = skeleton.startIncrementalLayout();
                let progress = skeleton.stepIncrementalLayout(generation, 0);
                for (let step = 0; step < 1000 && !progress.complete; step++) {
                    progress = skeleton.stepIncrementalLayout(generation, 0);
                }
                expect(progress.complete).toBe(true);
            } else {
                skeleton.calculate();
            }
            const pages = skeleton.getSkeletonData()!.pages;
            expect(pages[0].notes?.map((note) => note.noteId)).toEqual(['note']);
            const firstTable = [...pages[0].skeTables.values()][0];
            expect(firstTable).toBeDefined();
            expect(firstTable.rows[0].index).toBe(0);
            expect(firstTable.rows.length).toBeLessThan(10);
            expect(pages[0].marginTop + firstTable.top + firstTable.height).toBeLessThanOrEqual(pages[0].noteDecorations![0].top + 0.01);
            const rows = pages.flatMap((page) => [...page.skeTables.values()].flatMap((table) => table.rows));
            expect(rows.map((row) => row.index)).toEqual(Array.from({ length: 10 }, (_, index) => index));
        } finally {
            skeleton.dispose();
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    });

    it.each([1, 32].flatMap((repeatCount) => [false, true].flatMap((incremental) => ['keepLines', 'keepNext', 'widowControl'].map((constraint) => ({ repeatCount, incremental, constraint })))))('reflows page-local note markers for $constraint across $repeatCount paragraphs (incremental: $incremental)', ({ repeatCount, incremental, constraint }) => {
        const prefix = constraint === 'keepNext' ? 'Filler filler filler filler\rHeading \uFFFC\r' : 'Filler \uFFFC filler filler filler\r';
        const kept = constraint !== 'widowControl' ? 'One \uFFFC two three four five six seven eight nine ten.\r' : 'One two three four five six seven eight nine \uFFFC ten eleven twelve thirteen.\r';
        const dataStream = `${`${prefix}${kept}`.repeat(repeatCount)}\n`;
        const references = [...dataStream.matchAll(/\uFFFC/g)].map((match, index) => ({ index: match.index!, id: `note-${index}` }));
        const bed = createParagraphLayoutTestBed('', {
            documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, pageSize: { width: 120, height: constraint === 'widowControl' ? 128 : 120 }, marginTop: 10, marginBottom: 10, marginLeft: 10, marginRight: 10 },
            body: {
                dataStream,
                paragraphs: [...dataStream.matchAll(/\r/g)].map((match, index) => ({ startIndex: match.index!, paragraphId: `p-${index}`, paragraphStyle: constraint === 'keepNext'
                    ? { keepNext: index % 3 === 1 ? BooleanNumber.TRUE : BooleanNumber.FALSE, keepLines: index % 3 === 2 ? BooleanNumber.TRUE : BooleanNumber.FALSE }
                    : { [constraint]: index % 2 === 1 ? BooleanNumber.TRUE : BooleanNumber.FALSE } })),
                sectionBreaks: [{ sectionId: 'main', startIndex: dataStream.length - 1 }],
                customRanges: references.map(({ index, id }) => ({ rangeId: `ref-${id}`, rangeType: CustomRangeType.FOOTNOTE, startIndex: index, endIndex: index, wholeEntity: true, properties: { noteId: id } })),
            },
            noteSettings: { footnote: { restart: 'eachPage', startNumber: 9 } },
            notes: Object.fromEntries(references.map(({ id }) => [id, { type: 'footnote' as const, noteId: id, body: { dataStream: 'Note\r\n', paragraphs: [{ startIndex: 4, paragraphId: 'note-text' }], sectionBreaks: [{ startIndex: 5, sectionId: 'note-section' }] } }])),
        });
        try {
            const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
            if (incremental) {
                const generation = skeleton.startIncrementalLayout();
                let progress = skeleton.stepIncrementalLayout(generation, 0);
                for (let step = 0; step < 20_000 && !progress.complete; step++) {
                    progress = skeleton.stepIncrementalLayout(generation, 0);
                }
                expect(progress).toMatchObject({ complete: true, cancelled: false });
            } else {
                skeleton.calculate();
            }
            const pages = skeleton.getSkeletonData()!.pages;
            expect(pages.flatMap(getPageGlyphs).filter((glyph) => glyph.count > 0).map((glyph) => glyph.raw).join('')).toBe(dataStream);
            const referenceWidth = pages.flatMap(getPageGlyphs).find((glyph) => glyph.noteId === 'note-0')!.bBox.width;
            for (const page of pages) {
                const refs = getPageGlyphs(page).filter((glyph) => glyph.noteId);
                expect(refs.map((glyph) => glyph.content)).toEqual(refs.map((_, index) => String(9 + index)));
                for (const glyph of refs) {
                    if (glyph.content === '9') {
                        expect(glyph.bBox.width).toBeCloseTo(referenceWidth);
                    }
                    const note = page.notes?.find((fragment) => fragment.noteId === glyph.noteId && !fragment.continued);
                    expect(note).toBeDefined();
                    expect(getPageGlyphs(note!.page).find((item) => item.count === 0)?.content).toBe(glyph.content);
                }
                for (const section of page.sections) {
                    for (const column of section.columns) {
                        for (const line of column.lines) {
                            for (const divide of line.divides) {
                                for (let index = 1; index < divide.glyphGroup.length; index++) {
                                    const previous = divide.glyphGroup[index - 1];
                                    expect(divide.glyphGroup[index].left).toBeCloseTo(previous.left + previous.width);
                                }
                            }
                        }
                    }
                }
            }
            if (constraint === 'keepNext') {
                for (let index = 0; index < references.length; index += 2) {
                    const headingPage = pages.find((page) => getPageGlyphs(page).some((glyph) => glyph.noteId === references[index].id));
                    const followingPage = pages.find((page) => getPageGlyphs(page).some((glyph) => glyph.noteId === references[index + 1].id));
                    expect(headingPage).toBe(followingPage);
                }
            }
            const paragraphEnds = [...dataStream.matchAll(/\r/g)].filter((_, index) => constraint === 'keepNext' ? index % 3 === 2 : index % 2 === 1).map((match) => match.index!);
            for (const end of paragraphEnds) {
                const counts = pages.map((page) => page.sections.flatMap((section) => section.columns.flatMap((column) => column.lines)).filter((line) => line.paragraphIndex === end).length).filter((count) => count > 0);
                if (constraint !== 'widowControl') {
                    expect(counts).toHaveLength(1);
                } else {
                    expect(counts.every((count) => count >= 2)).toBe(true);
                }
            }
        } finally {
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    });

    it('places a table-first footnote marker in its first cell without consuming an editable character', () => {
        const T = DataStreamTreeTokenType;
        const tableStream = `${T.TABLE_START}${T.TABLE_ROW_START}${T.TABLE_CELL_START}First\r\n${T.TABLE_CELL_END}${T.TABLE_CELL_START}Second\r\n${T.TABLE_CELL_END}${T.TABLE_ROW_END}${T.TABLE_END}`;
        const dataStream = `${tableStream}After\r\n`;
        const bed = createNoteTestBed(600, {
            body: {
                dataStream,
                paragraphs: [...dataStream.matchAll(/\r/g)].map((match, index) => ({ startIndex: match.index!, paragraphId: `note-${index}` })),
                sectionBreaks: [{ startIndex: dataStream.length - 1, sectionId: 'note-section' }],
                tables: [{ tableId: 'note-table', startIndex: 0, endIndex: tableStream.length }],
            },
            tableSource: {
                'note-table': {
                    tableId: 'note-table',
                    align: 0,
                    indent: { v: 0 },
                    textWrap: 0,
                    position: { positionH: { relativeFrom: 0 }, positionV: { relativeFrom: 0 } },
                    dist: { distT: 0, distB: 0, distL: 0, distR: 0 },
                    size: { type: 0, width: { v: 300 } },
                    tableRows: [{ tableCells: [{}, {}], trHeight: { val: { v: 0 }, hRule: 0 } }],
                    tableColumns: [{ size: { type: 0, width: { v: 150 } } }, { size: { type: 0, width: { v: 150 } } }],
                },
            },
        });
        try {
            const pages = layoutNoteBody(bed.ctx, resolveNoteReferences(bed.dataModel.getSnapshot()).get(9)!, bed.sectionBreakConfig, {
                width: 320,
                firstPageHeight: 200,
                continuationPageHeight: 200,
            });
            const cells = pages.flatMap((page) => [...page.skeTables.values()].flatMap((table) => table.rows.flatMap((row) => row.cells)));
            expect(cells).toHaveLength(2);
            const first = getPageGlyphs(cells[0]);
            expect(first[0]).toMatchObject({ content: 'VIII', raw: '', count: 0 });
            expect(first.slice(1).map((glyph) => glyph.raw).join('')).toBe('First\r\n');
            expect(first[1].left).toBeCloseTo(first[0].left + first[0].width, 5);
            expect(getPageGlyphs(cells[1]).map((glyph) => glyph.raw).join('')).toBe('Second\r\n');
            expect([...pages.flatMap(getPageGlyphs), ...cells.flatMap(getPageGlyphs)].filter((glyph) => glyph.content === 'VIII')).toHaveLength(1);
        } finally {
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    });

    it.each(['footnote', 'endnote'] as const)('lays out editable tables in the %s separator', (kind) => {
        const T = DataStreamTreeTokenType;
        const tableStream = `${T.TABLE_START}${T.TABLE_ROW_START}${T.TABLE_CELL_START}Separator\r\n${T.TABLE_CELL_END}${T.TABLE_ROW_END}${T.TABLE_END}`;
        const stream = `${tableStream}\r\n`;
        const bed = createParagraphLayoutTestBed('Reference\uFFFC', {
            documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, pageSize: { width: 400, height: 600 } },
            body: { customRanges: [{ rangeId: 'ref', rangeType: kind === 'footnote' ? CustomRangeType.FOOTNOTE : CustomRangeType.ENDNOTE, startIndex: 9, endIndex: 9, wholeEntity: true, properties: { noteId: 'note' } }] },
            notes: { note: { noteId: 'note', type: kind, body: { dataStream: 'Note\r\n', paragraphs: [{ paragraphId: 'note-p', startIndex: 4 }], sectionBreaks: [{ sectionId: 'note-s', startIndex: 5 }] } } },
            noteSettings: { [kind]: { separator: {
                dataStream: stream,
                paragraphs: [...stream.matchAll(/\r/g)].map((match, index) => ({ paragraphId: `separator-${index}`, startIndex: match.index! })),
                sectionBreaks: [{ sectionId: 'separator-s', startIndex: stream.length - 1 }],
                tables: [{ tableId: 'separator-table', startIndex: 0, endIndex: tableStream.length }],
                tableSource: { 'separator-table': {
                    tableId: 'separator-table',
                    align: 0,
                    indent: { v: 0 },
                    textWrap: 0,
                    position: { positionH: { relativeFrom: 0 }, positionV: { relativeFrom: 0 } },
                    dist: { distT: 0, distB: 0, distL: 0, distR: 0 },
                    size: { type: 0, width: { v: 300 } },
                    tableRows: [{ tableCells: [{}], trHeight: { val: { v: 0 }, hRule: 0 } }],
                    tableColumns: [{ size: { type: 0, width: { v: 300 } } }],
                } },
            } } },
        });
        const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
        try {
            skeleton.calculate();
            const page = skeleton.getSkeletonData()!.pages[0];
            const separator = page.noteDecorations!.find((decoration) => decoration.kind === 'separator')!;
            const table = separator.page.skeTables.get('separator-table')!;
            expect(table).toBeDefined();
            expect(getPageGlyphs(table.rows[0].cells[0]).map((glyph) => glyph.raw).join('')).toBe('Separator\r\n');
            expect(page.notes![0].top).toBeGreaterThanOrEqual(separator.top + separator.page.height);
        } finally {
            skeleton.dispose();
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    });

    it('keeps the reference font separate from editable footnote text', () => {
        const bed = createNoteTestBed(600, {
            referenceTextStyle: { ff: 'Calibri', fs: 8, va: BaselineOffset.SUPERSCRIPT },
            body: {
                dataStream: 'Explanation\r\n',
                paragraphs: [{ startIndex: 11, paragraphId: 'note-text' }],
                sectionBreaks: [{ startIndex: 12, sectionId: 'note-section' }],
                textRuns: [{ st: 0, ed: 11, ts: { ff: 'Times New Roman', fs: 9.5, it: BooleanNumber.TRUE, cl: { rgb: '#FF0000' } } }],
            },
        });
        const pages = layoutNoteBody(bed.ctx, resolveNoteReferences(bed.dataModel.getSnapshot()).get(9)!, bed.sectionBreakConfig, {
            width: 320,
            columnCount: 1,
            firstPageHeight: 100,
            continuationPageHeight: 100,
        });
        try {
            const [marker, text] = getPageGlyphs(pages[0]);
            expect(marker).toMatchObject({ count: 0, ts: { fs: 8, va: BaselineOffset.SUPERSCRIPT } });
            expect(marker.fontStyle?.originFontSize).toBe(8);
            expect(marker.fontStyle?.fontSize).toBeLessThan(8);
            expect(marker.fontStyle?.fontFamily).toBe('Calibri');
            expect(marker.ts?.it).not.toBe(BooleanNumber.TRUE);
            expect(marker.ts?.cl?.rgb).not.toBe('#FF0000');
            expect(text.ts?.fs).toBe(9.5);
            expect(text.ts?.it).toBe(BooleanNumber.TRUE);
            expect(text.ts?.cl?.rgb).toBe('#FF0000');
            expect(text.ts?.va).not.toBe(BaselineOffset.SUPERSCRIPT);
            expect(text.fontStyle?.fontSize).toBe(9.5);
        } finally {
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    });

    it.each([1, 100])('lays out two notes in shared columns with a %i-length first note', (repeatCount) => {
        const noteText = 'Explanation with several words to wrap across lines.';
        const body = {
            dataStream: `${noteText}\r\n`,
            paragraphs: [{ paragraphId: 'p', startIndex: noteText.length }],
            sectionBreaks: [{ sectionId: 's', startIndex: noteText.length + 1 }],
        };
        const firstText = noteText.repeat(repeatCount);
        const firstBody = { dataStream: `${firstText}\r\n`, paragraphs: [{ paragraphId: 'first', startIndex: firstText.length }], sectionBreaks: [{ sectionId: 'first-section', startIndex: firstText.length + 1 }] };
        const bed = createParagraphLayoutTestBed('\uFFFC\uFFFC', {
            documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL },
            noteSettings: { footnote: { columnCount: 2 } },
            body: { customRanges: [0, 1].map((index) => ({
                rangeType: CustomRangeType.FOOTNOTE,
                rangeId: `ref-${index}`,
                startIndex: index,
                endIndex: index,
                wholeEntity: true,
                properties: { noteId: `note-${index}` },
            })) },
            notes: {
                'note-0': { type: 'footnote' as const, noteId: 'note-0', body: firstBody },
                'note-1': { type: 'footnote' as const, noteId: 'note-1', body: structuredClone(body) },
            },
        });
        const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
        try {
            skeleton.calculate();
            const pages = skeleton.getSkeletonData()!.pages;
            const notes = pages[0].notes!;
            if (repeatCount > 1) {
                const allNotes = pages.flatMap((page) => page.notes ?? []);
                expect(allNotes.length).toBeGreaterThan(2);
                expect(allNotes[allNotes.length - 1].noteId).toBe('note-1');
                expect(allNotes[allNotes.length - 1].continued).toBe(false);
                for (const [id, expected] of [['note-0', firstBody.dataStream], ['note-1', body.dataStream]]) {
                    const raw = allNotes.filter((note) => note.noteId === id).flatMap((note) =>
                        note.page.sections.flatMap((section) => section.columns.flatMap((column) =>
                            column.lines.flatMap((line) => line.divides.flatMap((divide) => divide.glyphGroup.filter((glyph) => glyph.count > 0).map((glyph) => glyph.raw)))))).join('');
                    expect(raw).toBe(expected);
                }
                return;
            }
            expect(notes).toHaveLength(2);
            expect(notes[0].page.sections[0].columns[0].lines.length).toBeGreaterThan(0);
            expect(notes[1].page.sections[0].columns[1].lines.length).toBeGreaterThan(0);
            expect(notes[0].top).toBe(notes[1].top);
            const column = notes[1].page.sections[0].columns[1];
            const line = column.lines[0];
            const divide = line.divides[0];
            const glyph = divide.glyphGroup.find((item) => item.count > 0)!;
            const point = Vector2.create(notes[1].left + column.left + divide.left + divide.paddingLeft + glyph.left + 1, notes[1].top + line.top + 1);
            expect(skeleton.findNodeByCoord(point, PageLayoutType.VERTICAL, 0, 0)?.segmentId).toBe('note-1');
            for (const note of notes) {
                const glyphs = note.page.sections.flatMap((section) => section.columns.flatMap((column) =>
                    column.lines.flatMap((line) => line.divides.flatMap((divide) => divide.glyphGroup))));
                expect(glyphs.filter((glyph) => glyph.count > 0).map((glyph) => glyph.raw).join('')).toBe(body.dataStream);
                expect(note.page.st).toBe(0);
            }
        } finally {
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    });

    it.each([1, 2, 3, 4])('continues rich paragraphs through %i columns without changing note character offsets', (columnCount) => {
        const bed = createNoteTestBed();
        const snapshot = bed.dataModel.getSnapshot();
        const reference = resolveNoteReferences(snapshot).get(9)!;
        const pages = layoutNoteBody(bed.ctx, reference, bed.sectionBreakConfig, {
            width: 320,
            columnCount,
            firstPageHeight: 45,
            continuationPageHeight: 100,
        });
        expect(pages.length).toBeGreaterThan(2);
        expect(pages.every((page) => page.sections[0].columns.length === columnCount)).toBe(true);
        expect(pages.every((page) => page.type === DocumentSkeletonPageType.NOTE && page.segmentId === 'note')).toBe(true);
        expect(pages[0].height).toBeLessThanOrEqual(47);
        expect(pages.slice(1).every((page) => page.height <= 102)).toBe(true);
        const glyphs = pages.flatMap((page) => page.sections.flatMap((section) => section.columns.flatMap(
            (column) => column.lines.flatMap((line) => line.divides.flatMap((divide) => divide.glyphGroup))
        )));
        expect(glyphs[0]).toMatchObject({ content: 'VIII', raw: '', count: 0 });
        expect(glyphs.filter((glyph) => glyph.count > 0).map((glyph) => glyph.raw).join('')).toBe(snapshot.notes!.note.body.dataStream);
        expect(pages[0].st).toBe(0);
        for (let index = 1; index < pages.length; index++) {
            expect(pages[index].st).toBe(pages[index - 1].ed + 1);
        }
        expect(snapshot.notes!.note.body.dataStream.startsWith('Explanation')).toBe(true);
        bed.viewModel.dispose();
        bed.dataModel.dispose();
    });

    it.each([
        { prefixCount: 0, rowCount: 1, referenceRow: 0 },
        { prefixCount: 11, rowCount: 1, referenceRow: 0 },
        { prefixCount: 14, rowCount: 1, referenceRow: 0 },
        { prefixCount: 0, rowCount: 20, referenceRow: 0 },
        { prefixCount: 0, rowCount: 20, referenceRow: 5 },
        { prefixCount: 0, rowCount: 20, referenceRow: 19 },
        { prefixCount: 0, rowCount: 20, referenceRow: 0, noteParagraphs: 30 },
        { prefixCount: 0, rowCount: 1, referenceRow: 0, cellParagraphs: 20 },
        { prefixCount: 0, rowCount: 1, referenceRow: 0, cellParagraphs: 20, referenceParagraph: 10 },
        { prefixCount: 0, rowCount: 1, referenceRow: 0, cellParagraphs: 20, referenceParagraph: 19 },
        { prefixCount: 0, rowCount: 1, referenceRow: 0, cellParagraphs: 20, columnCount: 2, referenceColumn: 1 },
        { prefixCount: 0, rowCount: 1, referenceRow: 0, cellParagraphs: 20, noteParagraphs: 30 },
        { prefixCount: 0, rowCount: 1, referenceRow: 0, cellParagraphs: 20, referenceParagraphs: [0, 10, 19] },
        { prefixCount: 0, rowCount: 1, referenceRow: 0, cellParagraphs: 20, referenceParagraphs: [0, 10, 19], restartEachPage: true },
        { prefixCount: 0, rowCount: 20, referenceRow: 0, referenceRows: [0, 4, 8, 12, 16, 19], restartEachPage: true, cantSplit: true, noteParagraphs: 1 },
        { prefixCount: 0, rowCount: 1, referenceRow: 0, cellParagraphs: 20, referenceParagraphs: [0, 10, 19], restartEachPage: true, startNumber: 9 },
        { prefixCount: 7, rowCount: 12, referenceRow: 0, referenceRows: [0, 3, 6, 9, 11], restartEachPage: true, cantSplit: true, noteParagraphs: 1, exactRowHeight: 30 },
        { prefixCount: 0, rowCount: 1, referenceRow: 0, cellParagraphs: 20, referenceParagraphs: [0, 10, 19], referenceColumns: [0, 1], columnCount: 2, restartEachPage: true, noteParagraphs: 1 },
        { prefixCount: 0, rowCount: 1, referenceRow: 0, cellParagraphs: 20, columnCount: 2, referenceColumns: [0, 1] },
    ].flatMap((sample, caseIndex) => [false, true].map((incremental) => ({ ...sample, incremental, caseIndex }))))('keeps table references with their notes (case $caseIndex, incremental: $incremental)', ({ prefixCount, rowCount, referenceRow, incremental, noteParagraphs = 4, cellParagraphs = 1, referenceParagraph = 0, columnCount = 1, referenceColumn = 0, referenceParagraphs = [referenceParagraph], referenceColumns = [referenceColumn], restartEachPage = false, startNumber = 1, cantSplit = false, referenceRows = [referenceRow], exactRowHeight = 0 }) => {
        const T = DataStreamTreeTokenType;
        const cellText = (row: number, column: number) => `${Array.from({ length: cellParagraphs }, (_, paragraph) =>
            `Cell${referenceRows.includes(row) && referenceColumns.includes(column) && referenceParagraphs.includes(paragraph) ? '\uFFFC' : ''}${T.PARAGRAPH}`).join('')}${T.SECTION_BREAK}`;
        const tableStream = `${T.TABLE_START}${Array.from({ length: rowCount }, (_, index) => `${T.TABLE_ROW_START}${Array.from({ length: columnCount }, (_, column) => `${T.TABLE_CELL_START}${cellText(index, column)}${T.TABLE_CELL_END}`).join('')}${T.TABLE_ROW_END}`).join('')}${T.TABLE_END}`;
        const prefix = 'Intro\r'.repeat(prefixCount);
        const dataStream = `${prefix}${tableStream}\r\n`;
        const noteStream = `${'Explanation\r'.repeat(noteParagraphs)}\n`;
        const references = [...dataStream.matchAll(/\uFFFC/g)].map((match, index) => ({ index: match.index!, id: `note-${index}` }));
        const bed = createParagraphLayoutTestBed('', {
            documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, pageSize: { width: 400, height: 200 } },
            body: {
                dataStream,
                paragraphs: [...dataStream.matchAll(/\r/g)].map((match, index) => ({ startIndex: match.index!, paragraphId: `p-${index}` })),
                sectionBreaks: [{ sectionId: 'main', startIndex: dataStream.length - 1 }],
                tables: [{ tableId: 'table', startIndex: prefix.length, endIndex: prefix.length + tableStream.length }],
                customRanges: references.map(({ index, id }) => ({ rangeId: `ref-${id}`, rangeType: CustomRangeType.FOOTNOTE, startIndex: index, endIndex: index, wholeEntity: true, properties: { noteId: id } })),
            },
            tableSource: {
                table: {
                    tableId: 'table',
                    align: 0,
                    indent: { v: 0 },
                    textWrap: 0,
                    size: { type: 0, width: { v: 300 } },
                    tableRows: Array.from({ length: rowCount }, () => ({ cantSplit: cantSplit ? 1 : 0, tableCells: Array.from({ length: columnCount }, () => ({ size: { type: 0, width: { v: 300 / columnCount } } })), trHeight: { val: { v: exactRowHeight }, hRule: exactRowHeight > 0 ? 2 : 0 } })),
                    tableColumns: Array.from({ length: columnCount }, () => ({ size: { type: 0, width: { v: 300 / columnCount } } })),
                },
            },
            noteSettings: { footnote: restartEachPage ? { restart: 'eachPage', startNumber } : undefined },
            notes: Object.fromEntries(references.map(({ id }) => [id, { type: 'footnote' as const, noteId: id, body: {
                dataStream: noteStream,
                paragraphs: [...noteStream.matchAll(/\r/g)].map((match, index) => ({ paragraphId: `note-${index}`, startIndex: match.index! })),
                sectionBreaks: [{ sectionId: 'note-section', startIndex: noteStream.length - 1 }],
            } }])),
        });
        const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
        try {
            if (incremental) {
                const generation = skeleton.startIncrementalLayout();
                let progress = skeleton.stepIncrementalLayout(generation, 0);
                for (let step = 0; step < 20_000 && !progress.complete; step++) {
                    progress = skeleton.stepIncrementalLayout(generation, 0);
                }
                expect(progress).toMatchObject({ complete: true, cancelled: false });
            } else {
                skeleton.calculate();
            }
            const pages = skeleton.getSkeletonData()!.pages;
            if (prefixCount === 0 && rowCount === 1 && cellParagraphs === 1) {
                expect(pages).toHaveLength(1);
            } else {
                expect(pages.length).toBeGreaterThan(1);
            }
            const tablePages = pages.filter((page) => page.skeTables.size > 0);
            if (restartEachPage) {
                const markerWidths = new Map<string, number>();
                for (const page of tablePages) {
                    const refs = [...page.skeTables.values()].flatMap((table) => table.rows.flatMap((row) => row.cells.flatMap(getPageGlyphs))).filter((glyph) => glyph.noteId);
                    expect(refs.map((glyph) => glyph.content)).toEqual(refs.map((_, index) => String(index + startNumber)));
                    for (const glyph of refs) {
                        const previousWidth = markerWidths.get(glyph.content);
                        if (previousWidth != null) {
                            expect(glyph.width).toBeCloseTo(previousWidth);
                        }
                        markerWidths.set(glyph.content, glyph.width);
                        const note = page.notes?.find((fragment) => fragment.noteId === glyph.noteId && !fragment.continued);
                        expect(note).toBeDefined();
                        expect(getPageGlyphs(note!.page).find((item) => item.count === 0)?.content).toBe(glyph.content);
                    }
                }
            }

            const rows = tablePages.flatMap((page) => [...page.skeTables.values()].flatMap((table) => table.rows));
            expect(new Set(rows.map((row) => row.index)).size).toBe(rowCount);
            for (let column = 0; column < columnCount; column++) {
                const text = rows.flatMap((row) => getPageGlyphs(row.cells[column])).filter((glyph) => glyph.count > 0).map((glyph) => glyph.raw).join('');
                expect(text).toBe(Array.from({ length: rowCount }, (_, row) => cellText(row, column)).join(''));
            }
            const page = tablePages.find((page) => [...page.skeTables.values()].some((table) =>
                table.rows.some((row) => row.cells.some((cell) => getPageGlyphs(cell).some((glyph) => glyph.noteId === 'note-0')))))!;
            expect(page.notes!.some((note) => note.noteId === 'note-0')).toBe(true);
            const fragments = pages.flatMap((page) => page.notes ?? []);
            expect(fragments[0].continued).toBe(false);
            for (const { id } of references) {
                const noteFragments = fragments.filter((fragment) => fragment.noteId === id);
                expect(noteFragments[0].continued).toBe(false);
                expect(noteFragments.slice(1).every((fragment) => fragment.continued)).toBe(true);
                expect(noteFragments.flatMap((fragment) => getPageGlyphs(fragment.page)).filter((glyph) => glyph.count > 0).map((glyph) => glyph.raw).join('')).toBe(noteStream);
            }
            const table = [...page.skeTables.values()][0];
            expect(page.marginTop + table.top + table.height).toBeLessThanOrEqual(page.noteDecorations![0].top + 0.01);
            for (const tablePage of tablePages) {
                if (tablePage.footnoteHeight) {
                    const bottom = Math.max(...[...tablePage.skeTables.values()].map((table) => table.top + table.height));
                    expect(tablePage.marginTop + bottom).toBeLessThanOrEqual(tablePage.noteDecorations![0].top + 0.01);
                }
            }
        } finally {
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    });

    it.each(['pageBottom', 'beneathText'] as const)('positions a short note at %s without changing its text', (position) => {
        const body = {
            dataStream: 'Explanation\r\n',
            paragraphs: [{ paragraphId: 'np', startIndex: 11 }],
            sectionBreaks: [{ sectionId: 'ns', startIndex: 12 }],
        };
        const bed = createNoteTestBed(600, { body });
        bed.dataModel.getSnapshot().noteSettings = { footnote: { position } };
        const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
        try {
            skeleton.calculate();
            const pages = skeleton.getSkeletonData()!.pages;
            expect(pages).toHaveLength(1);
            const page = pages[0];
            const note = page.notes![0];
            const separator = page.noteDecorations![0];
            const bodyLine = page.sections[0].columns[0].lines[0];
            const bodyBottom = page.marginTop + bodyLine.top + bodyLine.lineHeight;
            expect(note.top).toBeCloseTo(separator.top + separator.page.height);
            if (position === 'beneathText') {
                expect(separator.top).toBeCloseTo(bodyBottom);
                expect(note.top + note.page.height).toBeLessThan(page.pageHeight - page.marginBottom - 100);
            } else {
                expect(note.top + note.page.height).toBeCloseTo(page.pageHeight - page.marginBottom);
                expect(separator.top).toBeGreaterThan(bodyBottom + 100);
            }
            expect(getPageGlyphs(note.page).filter((glyph) => glyph.count > 0).map((glyph) => glyph.raw).join('')).toBe(body.dataStream);
        } finally {
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    });

    it.each([14, 15])('uses the Word compatibility separator on continued footnotes in mode %s', (mode) => {
        const bed = createNoteTestBed(200);
        const snapshot = bed.dataModel.getSnapshot();
        snapshot.documentStyle!.compatibilitySettings = { compatibilityMode: String(mode) };
        const makeBody = (text: string) => {
            const dataStream = `${text}\r\n`;
            return {
                dataStream,
                paragraphs: [...dataStream.matchAll(/\r/g)].map((match, index) => ({
                    paragraphId: `separator-${index}`,
                    startIndex: match.index!,
                })),
                sectionBreaks: [{ sectionId: 'separator', startIndex: dataStream.length - 1 }],
            };
        };
        const ordinary = makeBody('Ordinary separator\rSecond line');
        const continuation = makeBody('Legacy continuation');
        snapshot.noteSettings!.footnote!.separator = ordinary;
        snapshot.noteSettings!.footnote!.continuationSeparator = continuation;
        const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
        try {
            skeleton.calculate();
            const pages = skeleton.getSkeletonData()!.pages;
            expect(pages.length).toBeGreaterThan(1);
            for (const [index, page] of pages.entries()) {
                const useContinuation = index > 0 && mode === 14;
                const expectedKind = useContinuation ? 'continuationSeparator' : 'separator';
                const expectedBody = useContinuation ? continuation : ordinary;
                const decoration = page.noteDecorations![0];
                expect(decoration.kind).toBe(expectedKind);
                expect(getPageGlyphs(decoration.page).map((glyph) => glyph.raw).join('')).toBe(expectedBody.dataStream);
                expect(page.notes![0].top).toBeCloseTo(decoration.top + decoration.page.height);
                for (const note of page.notes!) {
                    expect(note.top + note.page.height).toBeLessThanOrEqual(page.pageHeight - page.marginBottom + 0.01);
                }
                const restored = hydrateDocumentSkeletonPage(serializeDocumentSkeletonPage(page, true), undefined, snapshot);
                expect(restored.noteDecorations![0].kind).toBe(expectedKind);
                expect(getPageGlyphs(restored.noteDecorations![0].page).map((glyph) => glyph.raw).join('')).toBe(expectedBody.dataStream);
            }
            const actual = pages.flatMap((page) => page.notes ?? []).flatMap((note) => getPageGlyphs(note.page)).filter((glyph) => glyph.count > 0).map((glyph) => glyph.raw).join('');
            expect(actual).toBe(snapshot.notes!.note.body.dataStream);
        } finally {
            skeleton.dispose();
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    });

    it('reserves custom separator and continuation notice paragraphs and publishes them to the Worker consumer', () => {
        const bed = createNoteTestBed(200);
        const makeBody = (text: string) => ({
            dataStream: `${text}\r\n`,
            paragraphs: [{ paragraphId: 'decoration', startIndex: text.length, paragraphStyle: { spaceBelow: { v: 17 } } }],
            sectionBreaks: [{ sectionId: 'decoration', startIndex: text.length + 1 }],
        });
        bed.dataModel.getSnapshot().noteSettings = { footnote: {
            separator: makeBody('Notes'),
            continuationSeparator: makeBody('Notes continued'),
            continuationNotice: makeBody('Continued on the following page'),
        } };
        const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
        try {
            skeleton.calculate();
            const pages = skeleton.getSkeletonData()!.pages;
            expect(pages.length).toBeGreaterThan(1);
            for (let index = 0; index < pages.length; index++) {
                const page = pages[index];
                const decorations = page.noteDecorations!;
                const separator = decorations[0];
                expect(separator.kind).toBe(index === 0 ? 'separator' : 'continuationSeparator');
                expect(getPageGlyphs(separator.page).map((glyph) => glyph.raw).join('')).toBe(index === 0 ? 'Notes\r\n' : 'Notes continued\r\n');
                expect(page.notes![0].top).toBeCloseTo(separator.top + separator.page.height);
                const lastLine = separator.page.sections[0].columns[0].lines.slice(-1)[0];
                expect(separator.page.height).toBeCloseTo(lastLine.top + lastLine.lineHeight + 17);
                const notice = decorations.find((decoration) => decoration.kind === 'continuationNotice');
                expect(Boolean(notice)).toBe(index < pages.length - 1);
                if (notice) {
                    const noteBottom = Math.max(...page.notes!.map((note) => note.top + note.page.height));
                    expect(notice.top).toBeCloseTo(noteBottom);
                    expect(notice.top + notice.page.height).toBeLessThanOrEqual(page.pageHeight - page.marginBottom + 0.01);
                }
                const patch = serializeDocumentSkeletonPage(page, true);
                expect(() => JSON.stringify(patch)).not.toThrow();
                const restored = hydrateDocumentSkeletonPage(patch, undefined, bed.dataModel.getSnapshot());
                const restoredPage = restored.noteDecorations![0].page;
                expect(restoredPage.sections[0].parent).toBe(restoredPage);
                expect(getPageGlyphs(restoredPage).map((glyph) => glyph.raw)).toEqual(getPageGlyphs(separator.page).map((glyph) => glyph.raw));
            }
        } finally {
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    });

    it.each([10, 11, 12, 13, 14, 15])('does not carry a speculative note when its reference line moves after %i paragraphs', (prefixCount) => {
        const prefix = 'Intro\r'.repeat(prefixCount);
        const dataStream = `${prefix}\uFFFC ${'A paragraph that wraps over several lines. '.repeat(8)}\r\n`;
        const noteStream = 'A short explanation.\r\n';
        const bed = createParagraphLayoutTestBed('', {
            documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, pageSize: { width: 400, height: 200 } },
            body: {
                dataStream,
                paragraphs: [...dataStream.matchAll(/\r/g)].map((match, index) => ({ startIndex: match.index!, paragraphId: `p-${index}` })),
                sectionBreaks: [{ sectionId: 'main', startIndex: dataStream.length - 1 }],
                customRanges: [{ rangeId: 'ref', rangeType: CustomRangeType.FOOTNOTE, startIndex: prefix.length, endIndex: prefix.length, wholeEntity: true, properties: { noteId: 'note' } }],
            },
            notes: { note: { type: 'footnote' as const, noteId: 'note', body: {
                dataStream: noteStream,
                paragraphs: [{ paragraphId: 'note-text', startIndex: noteStream.length - 2 }],
                sectionBreaks: [{ sectionId: 'note-section', startIndex: noteStream.length - 1 }],
            } } },
        });
        const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
        try {
            skeleton.calculate();
            const pages = skeleton.getSkeletonData()!.pages;
            const fragments = pages.flatMap((page) => page.notes ?? []);
            expect(fragments).toHaveLength(1);
            expect(fragments.flatMap((fragment) => getPageGlyphs(fragment.page)).filter((glyph) => glyph.count > 0).map((glyph) => glyph.raw).join('')).toBe(noteStream);
            expect(pages.find((page) => getPageGlyphs(page).some((glyph) => glyph.noteId === 'note'))?.notes).toHaveLength(1);
        } finally {
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    });

    it('uses short and full-width default separator marks on first and continued pages', () => {
        const bed = createNoteTestBed(200);
        const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
        try {
            skeleton.calculate();
            const pages = skeleton.getSkeletonData()!.pages;
            expect(pages.length).toBeGreaterThan(1);
            for (const [index, page] of pages.entries()) {
                const separator = page.noteDecorations![0];
                const marker = getPageGlyphs(separator.page).find((glyph) => glyph.noteSeparator)!;
                expect(marker.raw).toBe('\uFFFC');
                expect(marker.count).toBe(1);
                expect(marker.width).toBe(index === 0 ? 192 : page.pageWidth - page.marginLeft - page.marginRight);
            }
        } finally {
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    });

    it('publishes note fragments without parent cycles and restores their local hit-test hierarchy', () => {
        const bed = createNoteTestBed();
        const reference = resolveNoteReferences(bed.dataModel.getSnapshot()).get(9)!;
        const pages = layoutNoteBody(bed.ctx, reference, bed.sectionBreakConfig, {
            width: 180,
            firstPageHeight: 100,
            continuationPageHeight: 100,
        });
        bed.curPage.notes = [{
            noteId: 'note',
            referenceIndex: 9,
            continued: false,
            left: 20,
            top: 400,
            page: pages[0],
        }];
        const patch = serializeDocumentSkeletonPage(bed.curPage, true);
        expect(() => JSON.stringify(patch)).not.toThrow();
        const restored = hydrateDocumentSkeletonPage(patch, undefined, bed.dataModel.getSnapshot());
        const notePage = restored.notes![0].page;
        const section = notePage.sections[0];
        const column = section.columns[0];
        const line = column.lines[0];
        const divide = line.divides[0];
        expect(section.parent).toBe(notePage);
        expect(column.parent).toBe(section);
        expect(line.parent).toBe(column);
        expect(divide.glyphGroup[0].parent).toBe(divide);
        expect(notePage.st).toBe(0);
        expect(restored.notes![0].top).toBe(400);
        bed.viewModel.dispose();
        bed.dataModel.dispose();
    });

    it.each([false, true])('retains a long footnote while subsequent body paragraphs paginate (incremental: %s)', (incremental) => {
        const noteStream = `${Array.from({ length: 20 }, (_, index) => `Explanation ${index} that must continue onto a following page.\r`).join('')}\n`;
        const dataStream = `Reference\uFFFC\r${'Following body paragraph with enough text to occupy the page.\r'.repeat(12)}\n`;
        const bed = createParagraphLayoutTestBed('', {
            documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, pageSize: { width: 200, height: 180 }, marginTop: 10, marginBottom: 10, marginLeft: 10, marginRight: 10 },
            body: {
                dataStream,
                paragraphs: [...dataStream.matchAll(/\r/g)].map((match, index) => ({ startIndex: match.index!, paragraphId: `p-${index}` })),
                sectionBreaks: [{ startIndex: dataStream.length - 1, sectionId: 'main' }],
                customRanges: [{ rangeId: 'ref', rangeType: CustomRangeType.FOOTNOTE, startIndex: 9, endIndex: 9, wholeEntity: true, properties: { noteId: 'note' } }],
            },
            notes: { note: { type: 'footnote', noteId: 'note', body: { dataStream: noteStream, paragraphs: [...noteStream.matchAll(/\r/g)].map((match, index) => ({ startIndex: match.index!, paragraphId: `note-${index}` })), sectionBreaks: [{ startIndex: noteStream.length - 1, sectionId: 'note-section' }] } } },
        });
        const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
        try {
            if (incremental) {
                const generation = skeleton.startIncrementalLayout();
                let progress = skeleton.stepIncrementalLayout(generation, 0);
                for (let step = 0; step < 1000 && !progress.complete; step++) {
                    progress = skeleton.stepIncrementalLayout(generation, 0);
                }
                expect(progress.complete).toBe(true);
            } else {
                skeleton.calculate();
            }
            const pages = skeleton.getSkeletonData()!.pages;
            const fragments = pages.flatMap((page) => (page.notes ?? []).filter((note) => note.noteId === 'note'));
            const actual = fragments.flatMap((fragment) => getPageGlyphs(fragment.page)).filter((glyph) => glyph.count > 0).map((glyph) => glyph.raw).join('');
            expect(actual).toBe(noteStream);
            expect(fragments.length).toBeGreaterThan(1);
        } finally {
            skeleton.dispose();
            bed.viewModel.dispose();
            bed.dataModel.dispose();
        }
    });
});
