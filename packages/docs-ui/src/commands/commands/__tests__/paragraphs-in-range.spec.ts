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

import type { IParagraph } from '@univerjs/core';
import { BuildTextUtils } from '@univerjs/core';
import { describe, expect, it } from 'vitest';
import { getParagraphsInRangeFast } from '../util';

describe('the paragraphs a range touches', () => {
    it('are those of the whole document, read only around the range', () => {
        const parts = Array.from({ length: 40 }, (_, index) => `${'w'.repeat(1 + (index * 7) % 13)}\r`);
        const dataStream = `${parts.join('')}\n`;
        const paragraphs: IParagraph[] = [];
        let offset = -1;
        for (const part of parts) {
            offset += part.length;
            paragraphs.push({ startIndex: offset, paragraphId: `p${offset}` });
        }
        for (let start = 0; start < dataStream.length; start += 3) {
            for (const length of [0, 1, 5, 40, 200]) {
                const end = Math.min(dataStream.length - 1, start + length);
                const range = { startOffset: start, endOffset: end, collapsed: start === end };
                expect(getParagraphsInRangeFast(range, paragraphs, dataStream)).toEqual(
                    BuildTextUtils.range.getParagraphsInRange(range, paragraphs, dataStream)
                );
            }
        }
    });
});
