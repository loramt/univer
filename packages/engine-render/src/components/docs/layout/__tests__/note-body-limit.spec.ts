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
import { BooleanNumber, CustomRangeType, DocumentFlavor, SpacingRule } from '@univerjs/core';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { createParagraphLayoutTestBed } from '../block/paragraph/__tests__/create-paragraph-layout-test-bed';
import { DocumentSkeleton } from '../doc-skeleton';
import { FontCache } from '../shaping-engine/font-cache';
import { clearFontCreateConfigCache } from '../tools';

/**
 * Twelve paragraphs of one line 16 high, the tenth with the reference of a note of three lines 12 high, on a page
 * `pageHeight` high with margins of 20. Returns the lines of the body on the first page, and the lines of the note
 * there (the note continues on the next page when it has no room).
 */
function layout(pageHeight: number) {
    vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
        font: '',
        measureText(this: CanvasRenderingContext2D, value: string) {
            const match = this.font.match(/([\d.]+)(pt|px)/);
            const ratio = (match ? Number(match[1]) * (match[2] === 'px' ? 0.75 : 1) : 11) / 11;
            return { width: value.length * 4 * ratio, fontBoundingBoxAscent: 8 * ratio, fontBoundingBoxDescent: 2 * ratio, actualBoundingBoxAscent: 8 * ratio, actualBoundingBoxDescent: 2 * ratio };
        },
    } as unknown as CanvasRenderingContext2D);
    Reflect.set(FontCache, '_context', null);
    FontCache.invalidateMetrics(() => true);
    clearFontCreateConfigCache();
    const content = Array.from({ length: 12 }, (_, i) => `Riga ${i}${i === 9 ? '￼' : ''}\r`).join('');
    const dataStream = `${content}\n`;
    const reference = dataStream.indexOf('￼');
    const noteStream = `${Array.from({ length: 3 }, (_, i) => `Nota ${i}\r`).join('')}\n`;
    const exact = { lineSpacing: 16, spacingRule: SpacingRule.EXACT, snapToGrid: BooleanNumber.FALSE };
    const bed = createParagraphLayoutTestBed(content, {
        documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, textStyle: { ff: 'Arial', fs: 11 }, pageSize: { width: 400, height: pageHeight }, marginTop: 20, marginBottom: 20, marginLeft: 20, marginRight: 20 },
        body: {
            dataStream,
            paragraphs: [...dataStream.matchAll(/\r/g)].map((match) => ({ startIndex: match.index!, paragraphId: `p-${match.index}`, paragraphStyle: exact })),
            sectionBreaks: [{ sectionId: 'main', startIndex: dataStream.length - 1 }],
            customRanges: [{ rangeId: 'reference', rangeType: CustomRangeType.FOOTNOTE, startIndex: reference, endIndex: reference, wholeEntity: true, properties: { noteId: 'note' } }],
        },
        notes: {
            note: { type: 'footnote' as const, noteId: 'note', body: {
                dataStream: noteStream,
                paragraphs: [...noteStream.matchAll(/\r/g)].map((match, k) => ({ paragraphId: `n-${k}`, startIndex: match.index!, paragraphStyle: { lineSpacing: 12, spacingRule: SpacingRule.EXACT, snapToGrid: BooleanNumber.FALSE } })),
                sectionBreaks: [{ sectionId: 'note-section', startIndex: noteStream.length - 1 }],
            } } as IDocumentNote,
        },
    });
    const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
    try {
        skeleton.calculate();
        const pages = skeleton.getSkeletonData()!.pages;
        const first = pages[0];
        return {
            lines: first.sections.flatMap((section) => section.columns.flatMap((column) => column.lines)).length,
            noteLines: (first.notes ?? []).reduce((sum, fragment) => sum + Math.round((fragment.page?.height ?? 0) / 12), 0),
        };
    } finally {
        skeleton.dispose();
        bed.viewModel.dispose();
        bed.dataModel.dispose();
    }
}

describe('a body line with the reference of a note at the foot of the page', () => {
    afterEach(() => vi.restoreAllMocks());

    // The line stays on the page while the separator of the notes and the first line of its note fit below it, as a
    // line fits its room: exactly. On a page 222 high they end at its bottom, and the line stays; on a page 221 high
    // they pass it by 1 px, and the line goes to the next page with its note. Univer let the line stay up to 2 px past
    // the limit of its notes, over the separator.
    it.each([[222, 10, 1], [221, 9, 0], [220, 9, 0]])('on a page %s high, the first page holds %i lines and %i of the note', (pageHeight, lines, noteLines) => {
        expect(layout(pageHeight)).toEqual({ lines, noteLines });
    });
});
