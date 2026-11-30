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
import { CustomRangeType, DataStreamTreeTokenType } from '@univerjs/core';
import type { IDocumentSkeletonGlyph } from '../../../basics/i-document-skeleton-cached';
import { formatNoteNumber } from './note-numbering';

export function resolveHeaderFooterFieldGlyph(
    glyph: IDocumentSkeletonGlyph,
    startIndex: number,
    endIndex: number,
    customRanges: ICustomRange[],
    pageNumber: number,
    pageCount: number | undefined,
    pageNumberFormat?: string
): IDocumentSkeletonGlyph {
    if (!glyph.content || glyph.raw === DataStreamTreeTokenType.CUSTOM_RANGE_START ||
        glyph.raw === DataStreamTreeTokenType.CUSTOM_RANGE_END) {
        return glyph;
    }
    const fieldRange = customRanges.find((customRange) =>
        customRange.rangeType === CustomRangeType.FIELD &&
        customRange.startIndex <= startIndex &&
        customRange.endIndex >= endIndex &&
        typeof customRange.properties?.fieldType === 'string'
    );
    const fieldType = fieldRange?.properties?.fieldType?.toUpperCase();
    if (!fieldRange || (fieldType !== 'PAGE' && fieldType !== 'NUMPAGES')) {
        return glyph;
    }
    if (fieldType === 'NUMPAGES' && pageCount == null) {
        return glyph;
    }
    // FIELD endpoints are invisible sentinels. Paint the value once even when
    // the cached digits were split into several differently formatted runs.
    let content = '';
    if (startIndex === fieldRange.startIndex + 1) {
        const number = fieldType === 'PAGE' ? pageNumber : pageCount!;
        const formatted = formatFieldNumber(number, fieldType === 'PAGE' ? pageNumberFormat : undefined, String(fieldRange.properties?.instruction ?? ''));
        if (formatted == null) {
            return glyph;
        }
        content = formatted;
    }

    return content === glyph.content ? glyph : { ...glyph, content };
}

/**
 * A page number as a field shows it: in the format of its page, or as the field's switches \\* say (ARABIC, ROMAN,
 * ALPHABETIC, Upper, Lower); undefined for a switch the layout does not know, whose field keeps its last value.
 */
export function formatFieldNumber(number: number, pageNumberFormat: string | undefined, instruction: string): string | undefined {
    let content = formatNoteNumber(number, pageNumberFormat);
    for (const match of instruction.matchAll(/\\\*\s*(?:"([^"]*)"|([^\s\\]+))/g)) {
        const format = match[1] ?? match[2];
        if (/^ARABIC$/i.test(format)) {
            content = String(number);
        } else if (/^ROMAN$/i.test(format)) {
            content = formatNoteNumber(number, format === 'roman' ? 'lowerRoman' : 'upperRoman');
        } else if (/^ALPHABETIC$/i.test(format)) {
            content = formatNoteNumber(number, format === 'alphabetic' ? 'lowerLetter' : 'upperLetter');
        } else if (/^Upper$/i.test(format)) {
            content = content.toUpperCase();
        } else if (/^Lower$/i.test(format)) {
            content = content.toLowerCase();
        } else if (!/^(MERGEFORMAT|CHARFORMAT)$/i.test(format)) {
            return undefined;
        }
    }
    return content;
}

/** The page of a bookmark that a PAGEREF field shows: its number and the format of its page. */
export interface IPageReference {
    pageNumber: number;
    pageNumberFormat?: string;
}

/** The bookmark a PAGEREF field points to: the first word of its instruction after PAGEREF. */
export function getPageReferenceBookmark(instruction: unknown): string | undefined {
    const match = /^\s*PAGEREF\s+(?:"([^"]+)"|([^\s\\]+))/i.exec(String(instruction ?? ''));
    return match ? match[1] ?? match[2] : undefined;
}

/**
 * The key of the page a field of the body of a Word document shows, worked out by the last layout
 * (DocumentSkeleton._measurePageReferences): the bookmark of a PAGEREF field; for a PAGE or a NUMPAGES field, the field
 * itself, whose page is the one its text is on, or the number of the pages of the document. Word works them all out
 * when it makes its PDF (probe campi-aggiornati of the bench: a PAGE and a NUMPAGES field of the body that keep 99 in
 * the file show 1 and 4); the layout kept the values of the file.
 */
export function getBodyPageFieldKey(range: ICustomRange): string | undefined {
    const type = String(range.properties?.fieldType ?? '').toUpperCase();
    if (type === 'PAGEREF') {
        return getPageReferenceBookmark(range.properties?.instruction);
    }
    return type === 'PAGE' || type === 'NUMPAGES' ? `\u0000${type}:${range.rangeId}` : undefined;
}

/**
 * The glyph of a PAGEREF field with the page of its bookmark, worked out by the last layout (`pages`): the number
 * replaces the value the file keeps, as Word shows it in its PDF, where the table of contents of the Mosaico of Golden
 * Group has the pages of its headings and not those the file saved (pages 35 and 36: 36 for 34, 38 for 36). A field
 * with a switch the layout does not know (\\p, a picture), or whose bookmark has no page, keeps its value.
 */
export function resolvePageReferenceFieldGlyph(
    glyph: IDocumentSkeletonGlyph,
    startIndex: number,
    endIndex: number,
    customRanges: ICustomRange[],
    pages: ReadonlyMap<string, IPageReference>
): IDocumentSkeletonGlyph {
    if (!glyph.content || glyph.raw === DataStreamTreeTokenType.CUSTOM_RANGE_START ||
        glyph.raw === DataStreamTreeTokenType.CUSTOM_RANGE_END) {
        return glyph;
    }
    const fieldRange = customRanges.find((customRange) => {
        if (customRange.rangeType !== CustomRangeType.FIELD || customRange.startIndex > startIndex || customRange.endIndex < endIndex) {
            return false;
        }
        const key = getBodyPageFieldKey(customRange);
        return key != null && (String(customRange.properties?.fieldType ?? '').toUpperCase() === 'PAGEREF' || pages.has(key));
    });
    if (!fieldRange) {
        return glyph;
    }
    const instruction = String(fieldRange.properties?.instruction ?? '');
    const bookmark = getBodyPageFieldKey(fieldRange);
    const page = bookmark == null ? undefined : pages.get(bookmark);
    if (page == null || /\\[pP]\b/.test(instruction)) {
        return glyph;
    }
    let content = '';
    if (startIndex === fieldRange.startIndex + 1) {
        const formatted = formatFieldNumber(page.pageNumber, page.pageNumberFormat, instruction);
        if (formatted == null) {
            return glyph;
        }
        content = formatted;
    }
    return content === glyph.content ? glyph : { ...glyph, content };
}
