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

import { JSONX, TextX, TextXActionType } from '@univerjs/core';
import { describe, expect, it } from 'vitest';
import { isDecorationOnlyMutation } from '../doc.render-controller';

describe('a mutation of the decorations alone', () => {
    const jsonX = JSONX.getInstance();
    const decoration = { id: 'c1', type: 0, startIndex: 0, endIndex: 4 };

    it('needs no layout: the highlights are painted', () => {
        expect(isDecorationOnlyMutation(jsonX.insertOp(['body', 'customDecorations', 0], decoration))).toBe(true);
        expect(isDecorationOnlyMutation(jsonX.removeOp(['body', 'customDecorations', 0], decoration))).toBe(true);
        expect(isDecorationOnlyMutation(jsonX.replaceOp(['headers', 'h1', 'body', 'customDecorations'], [], [decoration]))).toBe(true);
    });

    it('is not a change of the text, nor of the other ranges', () => {
        const textX = new TextX();
        textX.push({ t: TextXActionType.INSERT, len: 1, body: { dataStream: 'x' } });
        expect(isDecorationOnlyMutation(jsonX.editOp(textX.serialize(), ['body']))).toBe(false);
        expect(isDecorationOnlyMutation(jsonX.insertOp(['body', 'customRanges', 0], { rangeId: 'r', startIndex: 0, endIndex: 1 }))).toBe(false);
        expect(isDecorationOnlyMutation(jsonX.replaceOp(['documentStyle', 'marginTop'], 10, 20))).toBe(false);
        expect(isDecorationOnlyMutation([] as never)).toBe(false);
    });
});
