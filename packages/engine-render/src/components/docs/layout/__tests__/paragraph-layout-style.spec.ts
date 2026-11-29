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

import type { IDocumentData } from '@univerjs/core';
import {
    DataStreamTreeTokenType,
    DocStyleType,
    DocumentDataModel,
    DocumentFlavor,
    LocaleService,
    LocaleType,
    PresetListType,
    Univer,
} from '@univerjs/core';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { GlyphType } from '../../../../basics/i-document-skeleton-cached';
import { DocumentViewModel } from '../../view-model/document-view-model';
import { createParagraphLayoutTestBed } from '../block/paragraph/__tests__/create-paragraph-layout-test-bed';
import { DocumentSkeleton } from '../doc-skeleton';
import { FontCache } from '../shaping-engine/font-cache';
import { clearFontCreateConfigCache, getFontCreateConfig } from '../tools';

const T = DataStreamTreeTokenType;

function mockCanvasTextMetrics(baseFontSize = 11, advance = 8) {
    Reflect.set(FontCache, '_context', null);
    FontCache.invalidateMetrics(() => true);
    return vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
        font: '',
        measureText(this: CanvasRenderingContext2D, text: string) {
            const size = this.font.match(/([\d.]+)(px|pt)/);
            const points = size ? Number(size[1]) * (size[2] === 'px' ? 0.75 : 1) : baseFontSize;
            return {
                width: text.length * advance * points / baseFontSize,
                fontBoundingBoxAscent: 8 * points / baseFontSize,
                fontBoundingBoxDescent: 2 * points / baseFontSize,
                actualBoundingBoxAscent: 8 * points / baseFontSize,
                actualBoundingBoxDescent: 2 * points / baseFontSize,
            };
        },
    } as unknown as CanvasRenderingContext2D);
}

function normalizeSkeleton(value: unknown): unknown {
    if (typeof value === 'number' && Object.is(value, -0)) {
        return 0;
    }
    if (value instanceof Map) {
        return [...value.entries()]
            .sort(([left], [right]) => String(left).localeCompare(String(right)))
            .map(([key, entryValue]) => [key, normalizeSkeleton(entryValue)]);
    }
    if (Array.isArray(value)) {
        return value.map(normalizeSkeleton);
    }
    if (value != null && typeof value === 'object') {
        return Object.fromEntries(
            Object.entries(value)
                .filter(([key]) => key !== 'parent')
                .map(([key, entryValue]) => [key, normalizeSkeleton(entryValue)])
        );
    }
    return value;
}

const STYLES: IDocumentData['styles'] = {
    Small: { name: 'Small', type: DocStyleType.paragraph, textStyle: { fs: 8 } },
    Big: { name: 'Big', type: DocStyleType.paragraph, textStyle: { fs: 20 }, paragraphStyle: { indentStart: { v: 30 } } },
    Listed: { name: 'Listed', type: DocStyleType.paragraph, bullet: { listType: PresetListType.ORDER_LIST, listId: 'styled-list', nestingLevel: 0 } },
};

/** Two paragraphs, "first" and "second", with the named styles given. */
function twoParagraphs(first: string | undefined, second: string | undefined): IDocumentData {
    const dataStream = `first${T.PARAGRAPH}second${T.PARAGRAPH}${T.SECTION_BREAK}`;
    return {
        id: 'paragraph-layout-style',
        body: {
            dataStream,
            textRuns: [{ st: 0, ed: dataStream.length, ts: {} }],
            paragraphs: [
                { paragraphId: 'first', startIndex: 5, ...(first ? { styleId: first } : {}) },
                { paragraphId: 'second', startIndex: 12, ...(second ? { styleId: second } : {}) },
            ],
            sectionBreaks: [{ sectionId: 'section', startIndex: dataStream.length - 1 }],
        },
        styles: structuredClone(STYLES),
        documentStyle: {
            documentFlavor: DocumentFlavor.TRADITIONAL,
            pageSize: { width: 400, height: 600 },
            marginTop: 20,
            marginBottom: 20,
            marginLeft: 20,
            marginRight: 20,
            textStyle: { ff: 'Arial', fs: 11 },
        },
    };
}

/** For each paragraph line of the first page: its text, the size of its letters, its left edge, and its bullet. */
function paragraphLines(skeleton: DocumentSkeleton) {
    const lines = skeleton.getSkeletonData()!.pages[0].sections[0].columns[0].lines;
    return lines.map((line) => {
        const glyphs = line.divides.flatMap((divide) => divide.glyphGroup);
        const letters = glyphs.filter((glyph) => /[a-z]/.test(glyph.content) && glyph.glyphType !== GlyphType.LIST);
        return {
            text: letters.map((glyph) => glyph.content).join(''),
            size: letters[0]?.ts?.fs,
            left: line.divides[0].left + (line.divides[0].paddingLeft ?? 0),
            bullet: glyphs.filter((glyph) => glyph.glyphType === GlyphType.LIST).map((glyph) => glyph.content).join(''),
        };
    });
}

describe('the style and the list of a paragraph, resolved once per paragraph', () => {
    let univer: Univer;
    let locale: LocaleService;
    let measure: ReturnType<typeof mockCanvasTextMetrics>;
    beforeEach(() => {
        measure = mockCanvasTextMetrics(11, 8);
        univer = new Univer();
        locale = univer.__getInjector().get(LocaleService);
        locale.setLocale(LocaleType.EN_US);
    });
    afterEach(() => {
        measure.mockRestore();
        univer.dispose();
    });

    function create(snapshot: IDocumentData) {
        const viewModel = new DocumentViewModel(new DocumentDataModel(structuredClone(snapshot)));
        return { viewModel, skeleton: DocumentSkeleton.create(viewModel, locale) };
    }

    function expectSameAsFresh(skeleton: DocumentSkeleton, snapshot: IDocumentData) {
        const fresh = create(snapshot).skeleton;
        fresh.calculate();
        expect(normalizeSkeleton(skeleton.getSkeletonData())).toEqual(normalizeSkeleton(fresh.getSkeletonData()));
        fresh.dispose();
    }

    it('gives each paragraph its own style in one layout', () => {
        const { skeleton } = create(twoParagraphs('Small', 'Big'));
        skeleton.calculate();
        expect(paragraphLines(skeleton)).toMatchObject([
            { text: 'first', size: 8, left: 0, bullet: '' },
            { text: 'second', size: 20, left: 30, bullet: '' },
        ]);
        skeleton.dispose();
    });

    it('lays a paragraph out again with its new style, named style or list', () => {
        const { viewModel, skeleton } = create(twoParagraphs('Small', 'Big'));
        skeleton.calculate();
        const relayout = (edit: (snapshot: IDocumentData) => void) => {
            const edited = structuredClone(viewModel.getDataModel().getSnapshot());
            edit(edited);
            viewModel.reset(new DocumentDataModel(edited));
            skeleton.makeDirty(true);
            skeleton.calculate();
            expectSameAsFresh(skeleton, edited);
            return paragraphLines(skeleton);
        };

        // the named style of a paragraph
        expect(relayout((snapshot) => {
            snapshot.body!.paragraphs![0].styleId = 'Big';
        })).toMatchObject([{ text: 'first', size: 20, left: 30 }, { text: 'second', size: 20, left: 30 }]);
        // the definition of a named style
        expect(relayout((snapshot) => {
            snapshot.styles!.Big.textStyle = { fs: 14 };
        })).toMatchObject([{ size: 14, left: 30 }, { size: 14, left: 30 }]);
        // the direct style of a paragraph, over its named style
        expect(relayout((snapshot) => {
            snapshot.body!.paragraphs![1].paragraphStyle = { indentStart: { v: 50 }, textStyle: { fs: 9 } };
        })).toMatchObject([{ size: 14, left: 30 }, { size: 9, left: 50 }]);
        // a list given to a paragraph, then through its named style, then taken away
        const listed = relayout((snapshot) => {
            snapshot.body!.paragraphs![0].bullet = { listType: PresetListType.BULLET_LIST, listId: 'direct-list', nestingLevel: 0 };
        });
        expect(listed[0].bullet).not.toBe('');
        expect(listed[1].bullet).toBe('');
        const styled = relayout((snapshot) => {
            delete snapshot.body!.paragraphs![0].bullet;
            snapshot.body!.paragraphs![1].styleId = 'Listed';
            delete snapshot.body!.paragraphs![1].paragraphStyle;
        });
        expect(styled[0].bullet).toBe('');
        expect(styled[1].bullet).toBe('1.');
        expect(relayout((snapshot) => {
            snapshot.styles!.Listed.bullet = undefined;
        }).map((line) => line.bullet)).toEqual(['', '']);
        skeleton.dispose();
    });

    it('follows a change of the paragraph between two configurations without clearing the caches', () => {
        // The paragraph mark is never in the cache of the configurations: only the resolution of its style is.
        clearFontCreateConfigCache();
        const paragraph: { startIndex: number; paragraphId: string; styleId?: string; paragraphStyle?: object; bullet?: object } = {
            startIndex: 5,
            paragraphId: 'changing',
            styleId: 'Small',
        };
        const { dataModel, viewModel, paragraphNode, sectionBreakConfig } = createParagraphLayoutTestBed('Hello', {
            body: { paragraphs: [paragraph] },
            styles: structuredClone(STYLES),
        });
        const mark = () => getFontCreateConfig(5, viewModel, paragraphNode, sectionBreakConfig, paragraph as never).textStyle;
        expect(mark().fs).toBe(8);
        paragraph.styleId = 'Big';
        expect(mark().fs).toBe(20);
        paragraph.paragraphStyle = { textStyle: { fs: 12 } };
        expect(mark().fs).toBe(12);
        delete paragraph.paragraphStyle;
        const styles = dataModel.getSnapshot().styles!;
        styles.Big = { ...styles.Big, textStyle: { fs: 16 } };
        expect(mark().fs).toBe(16);
        paragraph.bullet = { listType: PresetListType.BULLET_LIST, listId: 'mark-list', nestingLevel: 0 };
        const bulleted = getFontCreateConfig(5, viewModel, paragraphNode, sectionBreakConfig, paragraph as never);
        delete paragraph.bullet;
        const plain = getFontCreateConfig(5, viewModel, paragraphNode, sectionBreakConfig, paragraph as never);
        // the same paragraph, laid out with and without its list, as resolveDocumentParagraphBullet resolves it
        expect(plain.textStyle.fs).toBe(16);
        expect(bulleted.textStyle).not.toBe(plain.textStyle);
    });
});
