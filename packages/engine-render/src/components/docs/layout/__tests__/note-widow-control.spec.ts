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
 * Ten paragraphs of one line 16 high, then a paragraph of six lines 16 high with widow control, three words a line,
 * with the reference of a note of `noteLines` lines 12 high in its line `line`, on a page 600 high with margins of 20
 * (the separator of the notes is 10 high). Returns the lines of the body on the first page and the lines of the note
 * there.
 */
function layout(line: number, noteLines: number) {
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
    const word = 'a'.repeat(28);
    const words = Array.from({ length: 18 }, (_, i) => `${word}${i === line * 3 ? '￼' : ''}`).join(' ');
    const content = `${Array.from({ length: 10 }, (_, i) => `Riga ${i}\r`).join('')}${words}\r`;
    const dataStream = `${content}\n`;
    const reference = dataStream.indexOf('￼');
    const noteStream = `${Array.from({ length: noteLines }, (_, i) => `Nota ${i}\r`).join('')}\n`;
    const exact = { lineSpacing: 16, spacingRule: SpacingRule.EXACT, snapToGrid: BooleanNumber.FALSE, widowControl: BooleanNumber.TRUE };
    const bed = createParagraphLayoutTestBed(content, {
        documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, textStyle: { ff: 'Arial', fs: 11 }, pageSize: { width: 400, height: 600 }, marginTop: 20, marginBottom: 20, marginLeft: 20, marginRight: 20 },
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
        const first = skeleton.getSkeletonData()!.pages[0];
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

describe('widow control and the reference of a note at the foot of the page', () => {
    afterEach(() => vi.restoreAllMocks());

    // Word does not move the line of a reference to the next page for widow control: the lines widow control needs
    // stay with it, and the note continues on the next page with what no longer fits. Widow control moved the line,
    // and the note went with it to the next page (the verifier's probes v9-r2-par, N2 of the ninth check).
    it('keeps the second line with a first line that holds the reference of a long note', () => {
        // Ten lines and the first two of the paragraph (192 high), the separator and 29 lines of the note (358).
        expect(layout(0, 60)).toEqual({ lines: 12, noteLines: 29 });
    });

    it('keeps the second line with the first when the note fits under the first alone', () => {
        // Under the first line the 30 lines of the note fit whole (176 + 10 + 360 = 546), under the second they do
        // not (562): the note continues, with 29 lines on the page.
        expect(layout(0, 30)).toEqual({ lines: 12, noteLines: 29 });
    });

    it('keeps the last line with a next to last line that holds the reference of a long note', () => {
        // The whole paragraph (256 high), the separator and 24 lines of the note (288).
        expect(layout(4, 60)).toEqual({ lines: 16, noteLines: 24 });
    });

    it('leaves a paragraph that may break after the line of its reference as it was', () => {
        // The reference in the third line: three lines on each page, and the page ends with the line of the reference
        // (208 high), with the separator and 28 lines of the note (336).
        expect(layout(2, 60)).toEqual({ lines: 13, noteLines: 28 });
    });
});
