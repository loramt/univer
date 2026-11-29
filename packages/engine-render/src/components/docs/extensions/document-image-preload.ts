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

/**
 * Pictures that the layout knows a document will draw, loaded as soon as the layout finds them: a picture bullet of a
 * page far from the screen was first asked for by the painter of a PDF, which drew the page before the picture had
 * loaded, and the bullet stayed empty (the Mosaico of Golden Group, pages 349 and 350). The painter takes them from
 * here once they are loaded (FontAndBaseLine).
 */
const preloaded = new Map<string, HTMLImageElement>();

export function preloadDocumentImage(source: string): void {
    if (preloaded.has(source) || typeof Image === 'undefined') {
        return;
    }
    const image = new Image();
    image.src = source;
    preloaded.set(source, image);
}

/** A picture the layout loaded, once the browser has it. */
export function getPreloadedDocumentImage(source: string): HTMLImageElement | null {
    const image = preloaded.get(source);
    return image != null && image.complete && image.naturalWidth > 0 ? image : null;
}
