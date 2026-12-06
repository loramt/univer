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

import type { ICustomDecorationForInterceptor, ITextStyle, Nullable } from '@univerjs/core';
import { BooleanNumber, CustomDecorationType } from '@univerjs/core';

const COMMENT_LINE_COLOR = '#fcdf7e';
const COMMENT_ACTIVE_BACKGROUND = '#faedc2';

/**
 * The colors a comment decoration may carry, so that every author's comments are marked in that author's color, as
 * Word gives every reviewer one. An interceptor of `DOC_INTERCEPTOR_POINT.CUSTOM_DECORATION` sets them.
 *
 * - `lineColor`: the line under the commented text; `null` draws no line.
 * - `background`: the background of the commented text while its thread is not active; absent, none.
 * - `activeBackground`: the background while the thread is active.
 *
 * A color left out keeps Univer's: a yellow line, and a light yellow background on the active thread only.
 */
export interface ICommentDecorationColors {
    lineColor?: string | null;
    background?: string | null;
    activeBackground?: string | null;
}

export type ICustomDecorationWithColors = ICustomDecorationForInterceptor & ICommentDecorationColors;

export function getCustomDecorationStyle(customDecoration: ICustomDecorationWithColors): Nullable<ITextStyle> {
    if (customDecoration.type === CustomDecorationType.COMMENT) {
        const lineColor = customDecoration.lineColor === undefined ? COMMENT_LINE_COLOR : customDecoration.lineColor;
        const background = customDecoration.active
            ? (customDecoration.activeBackground === undefined ? COMMENT_ACTIVE_BACKGROUND : customDecoration.activeBackground)
            : customDecoration.background;

        return {
            ...lineColor
                ? {
                    bbl: {
                        s: BooleanNumber.TRUE,
                        cl: {
                            rgb: lineColor,
                        },
                        c: BooleanNumber.FALSE,
                    },
                }
                : null,
            ...background ? { bg: { rgb: background } } : null,
        };
    }

    return null;
}
