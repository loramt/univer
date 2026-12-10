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

import type { ICustomRange } from '@univerjs/core';
import { BooleanNumber, CustomRangeType, DataStreamTreeTokenType, DocumentFlavor, SpacingRule } from '@univerjs/core';
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { IDocumentSkeletonPage } from '../../../../basics/i-document-skeleton-cached';
import { createParagraphLayoutTestBed } from '../block/paragraph/__tests__/create-paragraph-layout-test-bed';
import { DocumentSkeleton } from '../doc-skeleton';
import { getPageReferenceBookmark } from '../header-footer-field';
import { FontCache } from '../shaping-engine/font-cache';

const T = DataStreamTreeTokenType;
const P = T.PARAGRAPH;

/** The text of the lines of a page of the body, with the values its fields show. */
function pageText(page: IDocumentSkeletonPage): string[] {
    return page.sections.flatMap((section) => section.columns.flatMap((column) => column.lines.map((line) =>
        line.divides.flatMap((divide) => divide.glyphGroup).map((glyph) => glyph.content).join(''))));
}

/**
 * A table of contents of `entries` lines, "Capitolo n" and a PAGEREF field to the bookmark of the n-th heading with the
 * value `cached`, then the headings, each after `filler` lines of 16 on pages of 200 (160 of body): the value the field
 * shows on each line of the first page, and the pages of the headings.
 */
function layout(entries: number, filler: number, cached = '99', instruction = (n: number) => `PAGEREF _Toc${n} \\h`, again = false) {
    Reflect.set(FontCache, '_context', null);
    FontCache.invalidateMetrics(() => true);
    vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
        font: '',
        measureText(this: CanvasRenderingContext2D, value: string) {
            return { width: value.length * 4, fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2, actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2 };
        },
    } as unknown as CanvasRenderingContext2D);
    let dataStream = '';
    const customRanges: ICustomRange[] = [];
    for (let n = 1; n <= entries; n++) {
        dataStream += `Capitolo ${n}\t`;
        const start = dataStream.length;
        dataStream += `${T.CUSTOM_RANGE_START}${cached}${T.CUSTOM_RANGE_END}`;
        customRanges.push({ rangeId: `field-${n}`, rangeType: CustomRangeType.FIELD, startIndex: start, endIndex: dataStream.length - 1, properties: { fieldType: 'PAGEREF', instruction: instruction(n) } });
        dataStream += P;
    }
    for (let n = 1; n <= entries; n++) {
        dataStream += Array.from({ length: filler }, (_, k) => `R${n}.${k}${P}`).join('');
        customRanges.push({ rangeId: `bookmark-${n}`, rangeType: CustomRangeType.BOOKMARK, startIndex: dataStream.length, endIndex: dataStream.length, properties: { name: `_Toc${n}` } });
        dataStream += `Titolo ${n}${P}`;
    }
    const content = dataStream;
    dataStream += T.SECTION_BREAK;
    const bed = createParagraphLayoutTestBed(content.slice(0, -1), {
        body: {
            dataStream,
            textRuns: [{ st: 0, ed: dataStream.length, ts: {} }],
            paragraphs: Array.from(dataStream).flatMap((token, startIndex) => token === P
                ? [{ startIndex, paragraphId: `p-${startIndex}`, paragraphStyle: { lineSpacing: 16, spacingRule: SpacingRule.EXACT, snapToGrid: BooleanNumber.FALSE } }]
                : []),
            sectionBreaks: [{ startIndex: dataStream.length - 1, sectionId: 'body' }],
            customRanges,
        },
        documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL, textStyle: { ff: 'Arial', fs: 11 }, pageSize: { width: 400, height: 200 }, marginLeft: 20, marginRight: 20, marginTop: 20, marginBottom: 20 },
    });
    const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
    try {
        skeleton.calculate();
        if (again) {
            // recalculate(): calculate() on the skeleton of a layout done already
            skeleton.makeDirty(true);
            skeleton.calculate();
        }
        const pages = skeleton.getSkeletonData()!.pages;
        const glyphs = pages.map((page) => page.sections.flatMap((section) => section.columns.flatMap((column) => column.lines.flatMap((line) =>
            line.divides.flatMap((divide) => divide.glyphGroup.map((glyph) => [glyph.content, glyph.width]))))));
        const toc = pageText(pages[0]).filter((line) => line.startsWith('Capitolo')).map((line) => line.replace(/^Capitolo \d+\t/, '').replace(/[\u001E\u001F\r]/g, ''));
        const headings = Array.from({ length: entries }, (_, k) => pages.findIndex((page) => pageText(page).some((line) => line.startsWith(`Titolo ${k + 1}`))) + 1);
        return { toc, headings, glyphs };
    } finally {
        bed.viewModel.dispose();
        bed.dataModel.dispose();
    }
}

describe('PAGEREF fields of the body', () => {
    afterEach(() => vi.restoreAllMocks());

    it('reads the bookmark of its instruction', () => {
        expect(getPageReferenceBookmark(' PAGEREF _Toc245811565 \\h ')).toBe('_Toc245811565');
        expect(getPageReferenceBookmark('PAGEREF "nome con spazi" \\p')).toBe('nome con spazi');
        expect(getPageReferenceBookmark('PAGE')).toBeUndefined();
    });

    // Word shows in its PDF the pages of the headings, not the values the file saved (the table of contents of the
    // Mosaico of Golden Group, pages 35 and 36: 36 for 34, 38 for 36).
    it('shows the page of its bookmark, not the value the file saved', () => {
        const { toc, headings } = layout(3, 12);
        expect(headings.every((page) => page > 1)).toBe(true);
        expect(toc).toEqual(headings.map(String));
    });

    // A value one digit longer or shorter moves the text after it: the layout is done again until the pages settle.
    it('shows the page also when its value has another width than the saved one', () => {
        const { toc, headings } = layout(2, 30, '1');
        expect(toc).toEqual(headings.map(String));
    });

    // The values of the same width in its font take the place of the saved ones in the layout just done; a value of
    // another width lays the document out again.
    it('lays the document out again only when a value changes width', () => {
        const passes = vi.spyOn(DocumentSkeleton.prototype as unknown as { _createSkeleton: () => void }, '_createSkeleton');
        // the headings are on pages 2, 3 and 4: a saved value of one digit has their width, one of two does not
        const inPlace = layout(3, 12, '7');
        expect(passes).toHaveBeenCalledTimes(1);
        passes.mockClear();
        const again = layout(3, 12, '77');
        expect(passes).toHaveBeenCalledTimes(2);
        expect(inPlace.toc).toEqual(inPlace.headings.map(String));
        expect(again.toc).toEqual(again.headings.map(String));
    });

    // A second calculate() on the same skeleton laid the fields out with the pages of the first one: the glyphs of the
    // table of contents were not those of a first layout (the Mosaico, pages 35 and 36: "36" for "3" and "6").
    it('lays the document out as a first layout when calculate() runs again on the same skeleton', () => {
        const once = layout(2, 100, '99');
        const twice = layout(2, 100, '99', undefined, true);
        expect(twice.glyphs).toEqual(once.glyphs);
        expect(twice.toc).toEqual(once.headings.map(String));
    });

    it('keeps the saved value for a switch it does not know and for a bookmark that is not there', () => {
        expect(layout(1, 12, '99', () => 'PAGEREF _Toc1 \\p').toc).toEqual(['99']);
        expect(layout(1, 12, '99', () => 'PAGEREF _Altro').toc).toEqual(['99']);
    });

    it('shows the page in the format its switches ask for', () => {
        const { toc, headings } = layout(1, 30, '99', () => 'PAGEREF _Toc1 \\* ROMAN');
        expect(toc).toEqual([['I', 'II', 'III', 'IV', 'V', 'VI'][headings[0] - 1]]);
    });
});

/**
 * `filler` lines of 16 on pages of 200 (160 of body), then a line with a PAGE and a NUMPAGES field that saved 99, then
 * `after` lines: the values the fields show, the page of their line and the pages of the document.
 */
function pageFields(filler: number, after: number, flavor = DocumentFlavor.TRADITIONAL) {
    Reflect.set(FontCache, '_context', null);
    FontCache.invalidateMetrics(() => true);
    vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
        font: '',
        measureText(this: CanvasRenderingContext2D, value: string) {
            return { width: value.length * 4, fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2, actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2 };
        },
    } as unknown as CanvasRenderingContext2D);
    let dataStream = Array.from({ length: filler }, (_, k) => `R${k}${P}`).join('');
    const customRanges: ICustomRange[] = [];
    dataStream += 'Pagina ';
    let start = dataStream.length;
    dataStream += `${T.CUSTOM_RANGE_START}99${T.CUSTOM_RANGE_END}`;
    customRanges.push({ rangeId: 'page', rangeType: CustomRangeType.FIELD, startIndex: start, endIndex: dataStream.length - 1, properties: { fieldType: 'PAGE', instruction: 'PAGE' } });
    dataStream += ' di ';
    start = dataStream.length;
    dataStream += `${T.CUSTOM_RANGE_START}99${T.CUSTOM_RANGE_END}`;
    customRanges.push({ rangeId: 'count', rangeType: CustomRangeType.FIELD, startIndex: start, endIndex: dataStream.length - 1, properties: { fieldType: 'NUMPAGES', instruction: 'NUMPAGES' } });
    dataStream += P;
    dataStream += Array.from({ length: after }, (_, k) => `S${k}${P}`).join('');
    const content = dataStream;
    dataStream += T.SECTION_BREAK;
    const bed = createParagraphLayoutTestBed(content.slice(0, -1), {
        body: {
            dataStream,
            textRuns: [{ st: 0, ed: dataStream.length, ts: {} }],
            paragraphs: Array.from(dataStream).flatMap((token, startIndex) => token === P
                ? [{ startIndex, paragraphId: `p-${startIndex}`, paragraphStyle: { lineSpacing: 16, spacingRule: SpacingRule.EXACT, snapToGrid: BooleanNumber.FALSE } }]
                : []),
            sectionBreaks: [{ startIndex: dataStream.length - 1, sectionId: 'body' }],
            customRanges,
        },
        documentStyle: { documentFlavor: flavor, textStyle: { ff: 'Arial', fs: 11 }, pageSize: { width: 400, height: 200 }, marginLeft: 20, marginRight: 20, marginTop: 20, marginBottom: 20 },
    });
    const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
    try {
        skeleton.calculate();
        const pages = skeleton.getSkeletonData()!.pages;
        const index = pages.findIndex((page) => pageText(page).some((line) => line.startsWith('Pagina ')));
        const line = pageText(pages[index]).find((text) => text.startsWith('Pagina '))!.replace(/[\u001E\u001F\r]/g, '');
        return { line, page: index + 1, count: pages.length };
    } finally {
        bed.viewModel.dispose();
        bed.dataModel.dispose();
    }
}

describe('PAGE and NUMPAGES fields of the body', () => {
    afterEach(() => vi.restoreAllMocks());

    // Word works them out when it makes its PDF (probe campi-aggiornati of the bench: saved 99, shown 1 and 4).
    it('show the page of their text and the pages of the document in a Word document', () => {
        const { line, page, count } = pageFields(14, 20);
        expect(page).toBe(2);
        expect(count).toBe(4);
        expect(line).toBe('Pagina 2 di 4');
        const first = pageFields(0, 2);
        expect(first.line).toBe('Pagina 1 di 1');
    });

    it('keep the saved values outside a Word document', () => {
        expect(pageFields(14, 20, DocumentFlavor.MODERN).line).toBe('Pagina 99 di 99');
    });
});
