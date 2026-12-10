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

import type { DocumentDataModel, IAccessor, IParagraph, ITextRange } from '@univerjs/core';
import { BuildTextUtils, IUniverInstanceService, UniverInstanceType } from '@univerjs/core';
import { DocSelectionManagerService } from '@univerjs/docs';

/** The index of the first paragraph whose end (startIndex) is at or after `offset`, by bisection. */
function firstParagraphFrom(paragraphs: readonly IParagraph[], offset: number): number {
    let low = 0;
    let high = paragraphs.length;
    while (low < high) {
        const middle = (low + high) >> 1;
        if (paragraphs[middle].startIndex < offset) {
            low = middle + 1;
        } else {
            high = middle;
        }
    }
    return low;
}

/**
 * The paragraphs a range touches, as BuildTextUtils.range.getParagraphsInRange gives them, reading only the paragraphs
 * around the range: that one reads every paragraph of the document, 45 ms on a document of a million characters, for
 * every keystroke and every menu that follows the selection.
 */
export function getParagraphsInRangeFast(
    range: ITextRange,
    paragraphs: readonly IParagraph[],
    dataStream: string
) {
    const from = firstParagraphFrom(paragraphs, Math.min(range.startOffset, range.endOffset));
    const to = firstParagraphFrom(paragraphs, Math.max(range.startOffset, range.endOffset));
    return BuildTextUtils.range.getParagraphsInRange(range, paragraphs.slice(from, to + 1) as IParagraph[], dataStream);
}

export function getCurrentParagraph(accessor: IAccessor) {
    const instanceService = accessor.get(IUniverInstanceService);
    const docSelectionManagerService = accessor.get(DocSelectionManagerService);
    const range = docSelectionManagerService.getActiveTextRange();
    const doc = instanceService.getCurrentUnitOfType<DocumentDataModel>(UniverInstanceType.UNIVER_DOC);
    if (!range || !range.collapsed || !doc || range.segmentId) {
        return false;
    }

    const paragraph = getParagraphsInRangeFast(range, doc.getBody()?.paragraphs ?? [], doc.getBody()?.dataStream ?? '')[0];
    return paragraph;
}
