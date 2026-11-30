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

import type { IParagraphBorder, Nullable } from '@univerjs/core';
import { DataStreamTreeTokenType } from '@univerjs/core';
import type { IDocumentSkeletonGlyph } from '../../../../basics/i-document-skeleton-cached';
import { getDocumentBorderWidth } from '../../page-borders';

/**
 * Word character borders (w:bdr). Word draws the box of a run with a border its space away from the text, and gives
 * it room: before the first character and after the last one of the run, and above and below the text of each line
 * that holds it, the room is the border's space and its width (corpus/mosaico/bordi-carattere: with a border of
 * 0.5 pt and a space of 4 pt the run starts 4.5 pt further right, the text after it 9 pt, the baseline of its line
 * is 4.5 pt lower and the next line 9 pt; the same with spaces of 0, 1 and 8 pt and a border of 1.5 pt).
 */
export function getTextBorderRoom(border: Nullable<IParagraphBorder>): number {
    const width = border ? getDocumentBorderWidth(border) : 0;
    return width > 0 ? Math.max(0, border!.padding ?? 0) + width : 0;
}

/** The border of a glyph of text that Word draws, if any: a paragraph mark and an empty placeholder have none. */
export function getGlyphTextBorder(glyph: IDocumentSkeletonGlyph | undefined): IParagraphBorder | undefined {
    if (!glyph?.content || glyph.streamType === DataStreamTreeTokenType.PARAGRAPH) {
        return undefined;
    }
    const border = glyph.ts?.textBorder;
    return border && getTextBorderRoom(border) > 0 ? border : undefined;
}

/** Whether two glyphs share one box: their borders are the same. */
export function isSameTextBorder(first: IParagraphBorder | undefined, second: IParagraphBorder | undefined): boolean {
    if (first == null || second == null) {
        return first === second;
    }
    return first.width === second.width &&
        (first.padding ?? 0) === (second.padding ?? 0) &&
        first.dashStyle === second.dashStyle &&
        (first.style ?? '') === (second.style ?? '') &&
        (first.color?.rgb ?? '') === (second.color?.rgb ?? '') &&
        (first.color?.th ?? '') === (second.color?.th ?? '');
}

/** The glyphs of text, in order: the paragraph mark and empty placeholders neither open nor close a box. */
function textGlyphs(glyphs: readonly IDocumentSkeletonGlyph[]): IDocumentSkeletonGlyph[] {
    return glyphs.filter((glyph) => glyph.content && glyph.streamType !== DataStreamTreeTokenType.PARAGRAPH);
}

/**
 * Gives the runs of a paragraph with a character border the room of their boxes beside their text: the first glyph
 * of each run of glyphs with the same border is wider by the room and draws its text the room further right, the
 * last one is wider by the room. The other glyphs of the run keep the room for the edge of a line (textBorderEdge):
 * where a line breaks inside the run Word closes the box after the last character of the line and opens it again
 * before the first one of the next line, each with the room (BC1 of the twenty-first check, the verifier's
 * p21-bordo-acapo: with a border of 0.5 pt and a space of 4 pt, the lines after the first begin 4.46 pt right of the
 * margin and the box of each line ends 4.46 pt after its last character).
 */
export function addTextBorderRoom(glyphs: readonly IDocumentSkeletonGlyph[]): void {
    const text = textGlyphs(glyphs);
    for (let index = 0; index < text.length; index++) {
        const glyph = text[index];
        const border = getGlyphTextBorder(glyph);
        if (!border) {
            continue;
        }
        const room = getTextBorderRoom(border);
        const edge: [number, number] = [0, 0];
        if (!isSameTextBorder(getGlyphTextBorder(text[index - 1]), border)) {
            glyph.width += room;
            glyph.xOffset += room;
        } else {
            edge[0] = room;
        }
        if (!isSameTextBorder(getGlyphTextBorder(text[index + 1]), border)) {
            glyph.width += room;
        } else {
            edge[1] = room;
        }
        glyph.textBorderEdge = edge;
    }
}

/**
 * The room a glyph of a box that goes on past it takes when it starts (side 0) or ends (side 1) a line, 0 for the
 * others or once given.
 */
export function getTextBorderEdge(glyph: IDocumentSkeletonGlyph | undefined, side: 0 | 1): number {
    return glyph?.textBorderEdge?.[side] ?? 0;
}

/**
 * Gives a glyph that starts (side 0) or ends (side 1) a line inside a run with a character border the room of the box
 * Word closes or opens there, once: the glyph is wider by it, and at the start draws its text the room further right.
 */
export function applyTextBorderEdge(glyph: IDocumentSkeletonGlyph | undefined, side: 0 | 1): boolean {
    const room = getTextBorderEdge(glyph, side);
    if (!glyph || room <= 0) {
        return false;
    }
    glyph.width += room;
    if (side === 0) {
        glyph.xOffset += room;
    } else {
        glyph.closesTextBorder = true;
    }
    glyph.textBorderEdge![side] = 0;
    return true;
}

/**
 * The last glyph of a line that is not a space, which closes the box of a character border that goes on to the next
 * line: the spaces after it hang past the end of the line, outside the box.
 */
export function getLineTextBorderEnd(glyphs: readonly IDocumentSkeletonGlyph[]): IDocumentSkeletonGlyph | undefined {
    for (let index = glyphs.length - 1; index >= 0; index--) {
        const glyph = glyphs[index];
        if (!glyph.content || glyph.streamType === DataStreamTreeTokenType.PARAGRAPH || glyph.width === 0) {
            continue;
        }
        if (glyph.content === DataStreamTreeTokenType.SPACE) {
            continue;
        }
        return glyph;
    }
    return undefined;
}

export interface ITextBorderBox {
    border: IParagraphBorder;
    /** The outer left and right of the box, in the coordinates of the glyphs' left. */
    left: number;
    right: number;
    /** How far the text of the run reaches above and below the baseline, without the room of the box. */
    ascent: number;
    descent: number;
    /** The box closed at the end of its line before its last glyphs: spaces that hang past the line. */
    closed?: boolean;
}

/** The boxes of the character borders of a line's glyphs: one for each run of glyphs with the same border. */
export function collectTextBorderBoxes(glyphs: readonly IDocumentSkeletonGlyph[]): ITextBorderBox[] {
    const boxes: ITextBorderBox[] = [];
    let current: ITextBorderBox | undefined;
    for (const glyph of textGlyphs(glyphs)) {
        const border = getGlyphTextBorder(glyph);
        if (!border) {
            current = undefined;
            continue;
        }
        if (!current || !isSameTextBorder(current.border, border)) {
            current = { border, left: glyph.left, right: glyph.left, ascent: 0, descent: 0 };
            boxes.push(current);
        }
        if (current.closed) {
            // a space after the end of the box at the end of the line (closesTextBorder)
            continue;
        }
        current.right = Math.max(current.right, glyph.left + glyph.width);
        current.closed = glyph.closesTextBorder === true;
        // Spaces take no height in a Word line: the box is as high as the characters of its run.
        if (glyph.content.trim() !== '') {
            current.ascent = Math.max(current.ascent, glyph.bBox.ba);
            current.descent = Math.max(current.descent, glyph.bBox.bd);
        }
    }
    return boxes.filter((box) => box.ascent + box.descent > 0);
}
