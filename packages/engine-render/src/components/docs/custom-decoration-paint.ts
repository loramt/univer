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

import type { ICustomDecoration, ITextStyle, Nullable } from '@univerjs/core';
import type { IDocumentSkeletonGlyph } from '../../basics/i-document-skeleton-cached';
import type { DocumentViewModel } from './view-model/document-view-model';
import { getCustomDecorationStyle } from './layout/style/custom-decoration';

/** The style each decorated glyph of a glyph group is painted with, by glyph. */
export type ICustomDecorationGlyphStyles = Map<IDocumentSkeletonGlyph, ITextStyle>;

/**
 * The custom decorations of a story (the body, a header, a footer, a note) as they are painted.
 *
 * A decoration is paint, not layout: the layout never looks at decorations, and the style of the text a decoration
 * covers (the background and the line of a comment) is resolved when its page is drawn, from the view model as it is at
 * that moment, through the interceptors of `DOC_INTERCEPTOR_POINT.CUSTOM_DECORATION`. A change of what a decoration
 * looks like (a thread selected, hovered, resolved, an author's colour) costs a repaint of the visible pages, and a
 * decoration added or removed changes no glyph's place. A glyph is found under a decoration by its offset in the story:
 * the start of its divide (`divide.st`) plus the characters of the glyphs before it, as `findCharIndexByPosition` counts
 * them.
 */
export class CustomDecorationPaint {
    /** Start and end (inclusive) of every decoration, sorted by start; ends as a running maximum for the search. */
    private readonly _starts: number[];
    private readonly _maxEnds: number[];

    private constructor(
        private readonly _viewModel: DocumentViewModel,
        decorations: ICustomDecoration[]
    ) {
        const sorted = decorations
            .filter((decoration) => decoration.endIndex >= decoration.startIndex)
            .map((decoration) => [decoration.startIndex, decoration.endIndex] as const)
            .sort((a, b) => a[0] - b[0]);
        this._starts = sorted.map(([start]) => start);
        let maxEnd = Number.NEGATIVE_INFINITY;
        this._maxEnds = sorted.map(([, end]) => {
            maxEnd = Math.max(maxEnd, end);
            return maxEnd;
        });
    }

    /** The decorations of a story to paint, or null when it has none: a document without decorations paints as before. */
    static of(viewModel: Nullable<DocumentViewModel>): CustomDecorationPaint | null {
        const decorations = viewModel?.getBody?.()?.customDecorations;
        if (viewModel == null || decorations == null || decorations.length === 0) {
            return null;
        }
        const paint = new CustomDecorationPaint(viewModel, decorations);
        return paint._starts.length > 0 ? paint : null;
    }

    /** Whether some decoration covers an offset of the story. */
    covers(offset: number): boolean {
        return this._overlaps(offset, offset);
    }

    /**
     * The style each glyph of a glyph group is painted with, for the glyphs under a decoration shown at this moment;
     * null when none is. `start` is the offset of the first glyph (the `st` of its divide).
     */
    styles(glyphGroup: readonly IDocumentSkeletonGlyph[], start: Nullable<number>): ICustomDecorationGlyphStyles | null {
        if (start == null || !Number.isFinite(start) || glyphGroup.length === 0) {
            return null;
        }
        let end = start;
        for (const glyph of glyphGroup) {
            end += glyph.count;
        }
        if (end <= start || !this._overlaps(start, end - 1)) {
            return null;
        }

        let styles: ICustomDecorationGlyphStyles | null = null;
        let offset = start;
        for (const glyph of glyphGroup) {
            const glyphOffset = offset;
            offset += glyph.count;
            if (glyph.count <= 0 || !glyph.content || !this.covers(glyphOffset)) {
                continue;
            }
            const decoration = this._viewModel.getCustomDecoration(glyphOffset);
            if (decoration == null || decoration.show === false) {
                continue;
            }
            const style = getCustomDecorationStyle(decoration);
            if (style == null || Object.keys(style).length === 0) {
                continue;
            }
            styles ??= new Map();
            styles.set(glyph, style);
        }
        return styles;
    }

    /** Whether some decoration overlaps the offsets from `from` to `to`, both included. */
    private _overlaps(from: number, to: number): boolean {
        // the decorations starting at or before `to`: the last of them by start
        let low = 0;
        let high = this._starts.length;
        while (low < high) {
            const middle = (low + high) >> 1;
            if (this._starts[middle] <= to) {
                low = middle + 1;
            } else {
                high = middle;
            }
        }
        return low > 0 && this._maxEnds[low - 1] >= from;
    }
}

/** The text style of a glyph as it is painted: its own, with the style of the decoration over it. */
export function getPaintedTextStyle(glyph: IDocumentSkeletonGlyph, styles: Nullable<ICustomDecorationGlyphStyles>) {
    const style = styles?.get(glyph);
    return style == null ? glyph.ts : { ...glyph.ts, ...style };
}
