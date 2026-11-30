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

import type { IDocDrawingBase, IDocumentData, IDocumentStyle, IObjectPositionV, Nullable } from '@univerjs/core';
import type { IDocumentSkeletonPage } from '../../basics/i-document-skeleton-cached';
import type { IDocTextBox } from './text-box';

/**
 * The content of a text box as a document of its own, which the layout measures and the painter draws: the module
 * has no layout of its own, so that the layout of the host can use it.
 */

/** The height of the page a text box is laid out on: longer than any content, so that it has one page. */
export const TEXT_BOX_PAGE_HEIGHT = 100000;

/** The width of the page of a content whose lines do not wrap: they take as long as they are. */
const UNWRAPPED_PAGE_WIDTH = 100000;

/** The text box of a drawing, when it has one. */
export function getDocTextBox(drawing: Nullable<IDocDrawingBase>): IDocTextBox | undefined {
    const textBox = (drawing as Nullable<IDocDrawingBase & { textBox?: unknown }>)?.textBox as Nullable<IDocTextBox>;
    return textBox && typeof textBox === 'object' && typeof textBox.body?.dataStream === 'string' ? textBox : undefined;
}

/**
 * The content of a text box as a document: one page as wide as the frame, its insets as margins, the settings of
 * the host document, and nothing of the host's headers, footers or drawings.
 */
export function createDocTextBoxData(textBox: IDocTextBox, frameWidth: number, host: IDocumentData, drawingId: string): IDocumentData {
    const insets = textBox.insets ?? {};
    const {
        defaultHeaderId: _defaultHeader,
        defaultFooterId: _defaultFooter,
        evenPageHeaderId: _evenHeader,
        evenPageFooterId: _evenFooter,
        firstPageHeaderId: _firstHeader,
        firstPageFooterId: _firstFooter,
        renderConfig: _renderConfig,
        ...style
    } = host.documentStyle ?? ({} as IDocumentStyle);
    return {
        ...host,
        id: `${host.id}::text-box::${drawingId}`,
        body: textBox.body,
        documentStyle: {
            ...style,
            // One page as long as the content: Word draws the lines that do not fit cut by the frame. A content
            // that does not wrap is laid out on lines as long as it takes.
            pageSize: {
                width: textBox.wrap === false ? Math.max(frameWidth, UNWRAPPED_PAGE_WIDTH) : frameWidth,
                height: TEXT_BOX_PAGE_HEIGHT,
            },
            marginTop: insets.top ?? 0,
            marginBottom: insets.bottom ?? 0,
            marginLeft: insets.left ?? 0,
            marginRight: insets.right ?? 0,
            marginHeader: 0,
            marginFooter: 0,
            useFirstPageHeaderFooter: 0,
            evenAndOddHeaders: 0,
            pageNumberStart: 1,
        } as IDocumentStyle,
        headers: {},
        footers: {},
        drawings: {},
        drawingsOrder: [],
    };
}

/**
 * The size of the content of a text box laid out on its page: the height of its lines, and the width of the longest
 * line without the spaces it ends with (for a content whose lines do not wrap), inside the insets.
 */
export function getDocTextBoxContentSize(page: Nullable<IDocumentSkeletonPage>): { width: number; height: number } {
    let width = 0;
    for (const section of page?.sections ?? []) {
        for (const column of section.columns) {
            for (const line of column.lines) {
                for (const divide of line.divides) {
                    const glyphs = divide.glyphGroup;
                    let last = glyphs.length - 1;
                    while (last >= 0 && (glyphs[last].content ?? '').trim() === '') {
                        last--;
                    }
                    if (last >= 0) {
                        width = Math.max(width, divide.left + divide.paddingLeft + glyphs[last].left + glyphs[last].width);
                    }
                }
            }
        }
    }
    return { width, height: page?.height ?? 0 };
}

/** Where the converter put a drawing, and the vertical anchor the file gave it (WordConversion::anchor). */
interface IWordAnchor {
    v?: { relativeFrom?: string; align?: Nullable<string> };
    at?: [unknown, Nullable<Partial<IObjectPositionV>>];
}

/**
 * How far Word moves a drawing anchored to the bottom margin from where the converter put it, at the bottom margin
 * of the file: Word measures from the bottom of the body, which a footer taller than the margin pushes up (the
 * bench's probe caselle-testata, F2: a box of the footer 7 pt into the bottom margin, 48 pt higher than the margin
 * of the file puts it). Down by the room the footer takes from the margin, a half of it for a drawing in the middle
 * of the margin and nothing for one at its foot; only while the drawing is where the converter put it.
 */
export function getBottomMarginShift(
    drawing: IDocDrawingBase,
    page: Partial<Pick<IDocumentSkeletonPage, 'marginBottom' | 'originMarginBottom'>>
): number {
    const anchor = (drawing as IDocDrawingBase & { wordAnchor?: IWordAnchor }).wordAnchor;
    if (anchor?.v?.relativeFrom !== 'bottomMargin' || page.marginBottom == null || page.originMarginBottom == null) {
        return 0;
    }
    const at = anchor.at?.[1];
    const now = drawing.docTransform?.positionV;
    if (
        at == null ||
        now == null ||
        at.relativeFrom !== now.relativeFrom ||
        (at.align ?? null) !== (now.align ?? null) ||
        Math.abs((at.posOffset ?? 0) - (now.posOffset ?? 0)) > 0.01
    ) {
        return 0;
    }
    const pushed = Math.max(0, page.marginBottom - page.originMarginBottom);
    const align = anchor.v.align;
    const share = align === 'bottom' || align === 'outside' ? 0 : align === 'center' ? 0.5 : 1;
    return -pushed * share;
}
