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

import { CustomRangeType, DocumentFlavor } from '@univerjs/core';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { IDocumentSkeletonCached, IDocumentSkeletonPage } from '../../../../basics/i-document-skeleton-cached';
import { createParagraphLayoutTestBed } from '../block/paragraph/__tests__/create-paragraph-layout-test-bed';
import { clonePageLayoutPlaceholderForPublish, clonePageMaterializationPlaceholderForPublish, DocumentSkeleton } from '../doc-skeleton';
import { FontCache } from '../shaping-engine/font-cache';

const NOTE = `${Array.from({ length: 60 }, (_, i) => `Explanation ${i + 1} with enough text to wrap onto another line.\r`).join('')}\n`;

/** Lines, a paragraph with the reference of a long note (it goes on over the next pages), more lines. */
function documentWith(edit?: { at: number; text: string }) {
    const lines = Array.from({ length: 8 }, (_, index) => `Line ${index + 1}\r`).join('');
    let content = `${lines}Reference￼\r${Array.from({ length: 30 }, (_, index) => `After ${index + 1}\r`).join('')}End`;
    let reference = lines.length + 9;
    if (edit != null) {
        content = content.slice(0, edit.at) + edit.text + content.slice(edit.at);
        if (edit.at <= reference) {
            reference += edit.text.length;
        }
    }
    return createParagraphLayoutTestBed(content, {
        documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, pageSize: { width: 400, height: 400 } },
        body: {
            dataStream: `${content}\r\n`,
            paragraphs: [...`${content}\r`.matchAll(/\r/g)].map((match, index) => ({ startIndex: match.index!, paragraphId: `p-${index}` })),
            sectionBreaks: [{ sectionId: 'main', startIndex: content.length + 1 }],
            customRanges: [{ rangeId: 'reference', rangeType: CustomRangeType.FOOTNOTE, startIndex: reference, endIndex: reference, wholeEntity: true, properties: { noteId: 'note' } }],
        },
        notes: {
            note: { type: 'footnote' as const, noteId: 'note', body: {
                dataStream: NOTE,
                paragraphs: [...NOTE.matchAll(/\r/g)].map((match, index) => ({ paragraphId: `note-${index}`, startIndex: match.index! })),
                sectionBreaks: [{ sectionId: 'note-section', startIndex: NOTE.length - 1 }],
            } },
        },
    });
}

/**
 * Whether every object under a note's page (through any property but the links to the parents) has its parent under
 * it too, or is the note's page whose parent is the note: nothing in it leads back to another page or skeleton.
 */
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

/** A page as a comparable value: everything but the links to the parents. */
function comparable(page: IDocumentSkeletonPage): string {
    return JSON.stringify(page, (key, value) => {
        if (key === 'parent') {
            return undefined;
        }
        return value instanceof Map ? [...value.entries()] : typeof value === 'number' ? Math.round(value * 1e6) / 1e6 : value;
    });
}

function layOutEdit(at: number, untilFirstPublication = false, priority = false) {
    const before = documentWith();
    const after = documentWith({ at, text: 'x' });
    const skeleton = DocumentSkeleton.create(before.viewModel, before.ctx.docsConfig.localeService);
    const expected = DocumentSkeleton.create(after.viewModel, after.ctx.docsConfig.localeService);
    skeleton.calculate();
    expected.calculate();
    const previous = skeleton.getSkeletonData()!;
    before.viewModel.reset(after.dataModel);
    // with `priority`, the caret of the edit: the publications keep the pages of the layout before around it (retained
    // pages, previews and placeholders)
    const generation = skeleton.startIncrementalLayout({ reason: 'edit', anchor: at, invalidation: { oldStart: at, oldEnd: at, newEnd: at + 1 }, ...(priority ? { priorityAnchor: at + 1 } : {}) });
    for (let step = 0; step < 10_000; step++) {
        // one block a slice: every page goes through a publication
        const progress = skeleton.stepIncrementalLayout(generation, 0, 1);
        if (progress.complete || (untilFirstPublication && progress.didPublish)) {
            break;
        }
    }
    return { skeleton, expected, previous, dispose: () => {
        skeleton.dispose();
        expected.dispose();
    } };
}

describe('the copies of a page with notes', () => {
    beforeEach(() => {
        // glyphs that take room (the canvas measures the outline font at 1024 px), so that the note goes on over pages
        Reflect.set(FontCache, '_context', null);
        FontCache.invalidateMetrics(() => true);
        vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
            font: '',
            measureText(value: string) {
                return { width: value.length * 420, fontBoundingBoxAscent: 800, fontBoundingBoxDescent: 200, actualBoundingBoxAscent: 800, actualBoundingBoxDescent: 200 };
            },
        } as unknown as CanvasRenderingContext2D);
    });
    afterEach(() => vi.restoreAllMocks());

    it('keep no reference to the page they copy nor to its skeleton', () => {
        // the pages a layout publishes before it ends: copies of the pages it is laying out
        const at = 3;
        const { skeleton, previous, dispose } = layOutEdit(at, true);
        try {
            const pages = (skeleton.getSkeletonData() as IDocumentSkeletonCached).pages;
            for (const page of pages) {
                for (const note of page.notes ?? []) {
                    expect(note.parent).toBe(page);
                    expect(note.page.parent).toBe(note);
                }
            }
            // each note is the copy's own: not a note of the pages the layout is laying out, and nothing under it leads
            // back to them or to their skeleton
            const laying = (Reflect.get(skeleton, '_activeLayout') as { ctx: { skeleton: IDocumentSkeletonCached } } | null)?.ctx.skeleton.pages ?? [];
            const layingNotes = new Set(laying.flatMap((page) => page.notes ?? []));
            const notes = pages.flatMap((page) => page.notes ?? []);
            expect(notes.length).toBeGreaterThan(0);
            expect(layingNotes.size).toBeGreaterThan(0);
            for (const note of notes) {
                expect(layingNotes.has(note)).toBe(false);
                expect(selfContained(note)).toBe(true);
            }
            expect(previous.pages.flatMap((page) => page.notes ?? []).some((note) => notes.includes(note))).toBe(false);
        } finally {
            dispose();
        }
    });

    it.each([
        ['layout', clonePageLayoutPlaceholderForPublish],
        ['materialization', clonePageMaterializationPlaceholderForPublish],
    ] as const)('make %s placeholders that keep nothing of the page they stand for, its notes included', (_kind, placeholderOf) => {
        const bed = documentWith();
        const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
        try {
            skeleton.calculate();
            const pages = skeleton.getSkeletonData()!.pages;
            const withNotes = pages.filter((page) => (page.notes?.length ?? 0) > 0);
            expect(withNotes.length).toBeGreaterThan(0);
            for (const page of withNotes) {
                const placeholder = placeholderOf(page);
                // a placeholder draws nothing: a note of the page kept the page as its parent, and through it the
                // skeleton the page came from, for as long as the placeholder stood in a layout
                const reachesSource = (value: unknown, seen = new Set<unknown>()): boolean => {
                    if (value == null || typeof value !== 'object' || seen.has(value)) {
                        return false;
                    }
                    if (value === page || value === page.sections) {
                        return true;
                    }
                    seen.add(value);
                    const items = value instanceof Map ? [...value.values()] : Object.values(value as Record<string, unknown>);
                    return items.some((item) => reachesSource(item, seen));
                };
                expect(reachesSource({ ...placeholder, parent: undefined })).toBe(false);
            }
        } finally {
            skeleton.dispose();
        }
    });

    it.each([3, 150, 600])('publish pages, placeholders and previews included, whose notes are their own, for an edit at %i', (at) => {
        const { skeleton, dispose } = layOutEdit(at, true, true);
        try {
            const pages = (skeleton.getSkeletonData() as IDocumentSkeletonCached).pages;
            for (const page of pages) {
                for (const note of page.notes ?? []) {
                    expect(note.parent).toBe(page);
                    expect(selfContained(note)).toBe(true);
                }
            }
        } finally {
            dispose();
        }
    });

    it.each([
        ['before the reference', 3],
        ['after the note', 150],
    ])('lay out an edit %s as calculate() does, with the note that goes on over the next pages', (_where, at) => {
        const { skeleton, expected, dispose } = layOutEdit(at);
        try {
            const shown = skeleton.getSkeletonData()!.pages;
            const laid = expected.getSkeletonData()!.pages;
            expect(laid.flatMap((page) => page.notes ?? []).filter((note) => note.continued).length).toBeGreaterThan(0);
            expect(shown.map(comparable)).toEqual(laid.map(comparable));
        } finally {
            dispose();
        }
    });
});
