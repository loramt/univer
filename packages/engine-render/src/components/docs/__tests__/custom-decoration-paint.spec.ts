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

import type { ICustomDecorationForInterceptor, Nullable } from '@univerjs/core';
import { BooleanNumber, CustomDecorationType, DocumentFlavor } from '@univerjs/core';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { IDocumentSkeletonGlyph } from '../../../basics/i-document-skeleton-cached';
import type { ICustomDecorationWithColors } from '../layout/style/custom-decoration';
import type { DocumentViewModel } from '../view-model/document-view-model';
import { setupRenderTestEnv } from '../../../__tests__/render-test-utils';
import { GlyphType } from '../../../basics/i-document-skeleton-cached';
import { Canvas } from '../../../canvas';
import { CustomDecorationPaint } from '../custom-decoration-paint';
import { Documents } from '../document';
import { collectBackgroundGlyphRuns } from '../extensions/background-runs';
import { createParagraphLayoutTestBed } from '../layout/block/paragraph/__tests__/create-paragraph-layout-test-bed';
import { DocumentSkeleton } from '../layout/doc-skeleton';

const TEXT = 'Plain words then the commented passage and more';
const START = TEXT.indexOf('commented');
const END = TEXT.indexOf(' and') - 1;

function decorationBody() {
    return { customDecorations: [{ id: 'thread', type: CustomDecorationType.COMMENT, startIndex: START, endIndex: END }] };
}

/** An interceptor as a comment plugin registers it, answering with the look it holds at the moment it is asked. */
function intercept(viewModel: DocumentViewModel, look: () => Nullable<Partial<ICustomDecorationWithColors>>) {
    return viewModel.registerCustomRangeInterceptor({
        getCustomRange: (index) => viewModel.getCustomRangeRaw(index),
        getCustomDecoration: (index): Nullable<ICustomDecorationForInterceptor> => {
            const raw = viewModel.getCustomDecorationRaw(index);
            const current = look();
            return raw && current ? { ...raw, ...current } : raw;
        },
    });
}

function glyphsOf(skeleton: DocumentSkeleton) {
    return skeleton.getSkeletonData()!.pages.flatMap((page) => page.sections.flatMap((section) =>
        section.columns.flatMap((column) => column.lines.flatMap((line) =>
            line.divides.flatMap((divide) => divide.glyphGroup)))));
}

function glyph(content: string, left: number, count = content.length, extra: Partial<IDocumentSkeletonGlyph> = {}) {
    return { content, raw: content, count, left, width: 10, xOffset: 0, glyphType: GlyphType.LETTER, ts: {}, ...extra } as IDocumentSkeletonGlyph;
}

describe('custom decorations are paint', () => {
    let restoreEnv: () => void;
    let canvas: Canvas;

    beforeEach(() => {
        restoreEnv = setupRenderTestEnv().restore;
        canvas = new Canvas({ width: 800, height: 500, pixelRatio: 1 });
    });

    afterEach(() => {
        canvas.dispose();
        restoreEnv();
        vi.restoreAllMocks();
    });

    it('lays a document out without asking for its decorations, each glyph where it is without them', () => {
        const plain = createParagraphLayoutTestBed(TEXT, { documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL } });
        const decorated = createParagraphLayoutTestBed(TEXT, {
            documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL },
            body: decorationBody(),
        });
        const asked = vi.fn(() => ({ show: true, active: true, background: '#123456', lineColor: '#654321' }));
        const interception = intercept(decorated.viewModel, asked);
        const plainSkeleton = DocumentSkeleton.create(plain.viewModel, plain.ctx.docsConfig.localeService);
        const decoratedSkeleton = DocumentSkeleton.create(decorated.viewModel, decorated.ctx.docsConfig.localeService);
        try {
            plainSkeleton.calculate();
            decoratedSkeleton.calculate();
            expect(asked).not.toHaveBeenCalled();
            const place = (item: IDocumentSkeletonGlyph) => [item.content, item.left, item.width, item.ts?.bg ?? null, item.ts?.bbl ?? null];
            expect(glyphsOf(decoratedSkeleton).map(place)).toEqual(glyphsOf(plainSkeleton).map(place));
        } finally {
            interception.dispose();
            plainSkeleton.dispose();
            decoratedSkeleton.dispose();
        }
    });

    it('paints a decoration as it looks when the page is drawn, without laying the document out again', () => {
        const bed = createParagraphLayoutTestBed(TEXT, {
            documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL },
            body: decorationBody(),
        });
        let look: Nullable<Partial<ICustomDecorationWithColors>> = { show: true, active: false, lineColor: null, background: '#aabbcc', activeBackground: '#334455' };
        const interception = intercept(bed.viewModel, () => look);
        const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
        const documents = bed.injector.createInstance(Documents, 'decorations', skeleton);
        const context = canvas.getContext();
        const fills: Array<{ color: string; x: number; width: number }> = [];
        const lines: string[] = [];
        const fillRect = context.fillRect.bind(context);
        vi.spyOn(context, 'fillRect').mockImplementation((x, y, width, height) => {
            fills.push({ color: String(context.fillStyle).toLowerCase(), x, width });
            fillRect(x, y, width, height);
        });
        const stroke = context.stroke.bind(context);
        vi.spyOn(context, 'stroke').mockImplementation((path?: Path2D) => {
            lines.push(String(context.strokeStyle).toLowerCase());
            stroke(path);
        });
        const calculate = vi.spyOn(skeleton, 'calculate');
        const draw = () => {
            fills.length = 0;
            lines.length = 0;
            documents.draw(context);
            return { fills: fills.filter((fill) => fill.color !== '#ffffff'), lines: [...lines] };
        };
        try {
            skeleton.calculate();
            calculate.mockClear();
            const glyphs = glyphsOf(skeleton);
            const commented = glyphs.slice(START, END + 1);
            const span = commented.reduce((width, item) => width + item.width, 0);

            // at rest: the background of the decoration under its glyphs only, one run, no line
            const rest = draw();
            expect(rest.fills.map((fill) => fill.color)).toEqual(['#aabbcc']);
            expect(rest.fills[0].width).toBeCloseTo(span + 1, 5);
            expect(rest.lines).not.toContain('#fcdf7e');

            // the thread read: the active background, at once
            look = { ...look, active: true };
            expect(draw().fills.map((fill) => fill.color)).toEqual(['#334455']);

            // the default line of Univer when a plugin keeps it
            look = { show: true, active: false };
            const underlined = draw();
            expect(underlined.fills).toEqual([]);
            // under every glyph of the passage, its spaces too
            expect(underlined.lines.filter((color) => color === '#fcdf7e').length).toBe(commented.length);

            // hidden (a resolved thread): nothing
            look = { show: false };
            const hidden = draw();
            expect(hidden.fills).toEqual([]);
            expect(hidden.lines).not.toContain('#fcdf7e');

            expect(calculate).not.toHaveBeenCalled();
            // the glyphs keep their own style: the layout holds no colour of the decoration
            expect(glyphs.every((item) => item.ts?.bg == null && item.ts?.bbl == null)).toBe(true);
        } finally {
            interception.dispose();
            documents.dispose();
            skeleton.dispose();
        }
    });

    it('paints a document without decorations exactly as before, through no decoration path', () => {
        const bed = createParagraphLayoutTestBed(TEXT, { documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL } });
        const asked = vi.spyOn(bed.viewModel, 'getCustomDecoration');
        const skeleton = DocumentSkeleton.create(bed.viewModel, bed.ctx.docsConfig.localeService);
        const documents = bed.injector.createInstance(Documents, 'plain', skeleton);
        try {
            skeleton.calculate();
            documents.draw(canvas.getContext());
            expect(asked).not.toHaveBeenCalled();
            expect(CustomDecorationPaint.of(bed.viewModel)).toBeNull();
        } finally {
            documents.dispose();
            skeleton.dispose();
        }
    });

    it('finds the glyphs under a decoration by their offsets, past a list marker and in a later divide', () => {
        const decorations = [
            { id: 'a', type: CustomDecorationType.COMMENT, startIndex: 12, endIndex: 13 },
            { id: 'b', type: CustomDecorationType.COMMENT, startIndex: 20, endIndex: 30 },
        ];
        const looks: Record<string, ICustomDecorationWithColors> = {};
        const viewModel = {
            getBody: () => ({ customDecorations: decorations }),
            getCustomDecoration: (index: number) => {
                const raw = decorations.find((item) => item.startIndex <= index && index <= item.endIndex);
                return raw && { ...raw, ...looks[raw.id] };
            },
        } as unknown as DocumentViewModel;
        looks.a = { ...decorations[0], background: '#010203' };
        looks.b = { ...decorations[1], lineColor: '#0a0b0c' };
        const paint = CustomDecorationPaint.of(viewModel)!;

        // a list marker counts no character: the divide starts at 10, "x" is 10, "yz" (one glyph of two) 11-12, "w" 13
        const marker = glyph('1.', 0, 0, { glyphType: GlyphType.LIST });
        const group = [marker, glyph('x', 10), glyph('yz', 20, 2), glyph('w', 30), glyph('v', 40)];
        const styles = paint.styles(group, 10)!;
        expect([...styles.keys()].map((item) => item.content)).toEqual(['w']);
        expect(styles.get(group[3])).toEqual({ bg: { rgb: '#010203' }, bbl: { s: BooleanNumber.TRUE, cl: { rgb: '#fcdf7e' }, c: BooleanNumber.FALSE } });
        expect(paint.styles(group, 0)).toBeNull();
        expect(paint.styles(group, undefined)).toBeNull();

        // the background runs take the decoration's background, the glyphs keep their own style
        const runs = collectBackgroundGlyphRuns(group, styles);
        expect(runs.map((run) => [run.left, run.width, run.glyph.ts?.bg?.rgb])).toEqual([[30, 10, '#010203']]);
        expect(group[3].ts).toEqual({});

        // a later divide of the same line, under the second decoration, with the line of its colour
        const later = [glyph('p', 0), glyph('q', 10)];
        const lineStyles = paint.styles(later, 29)!;
        expect([...lineStyles.values()].map((style) => style.bbl?.cl?.rgb)).toEqual(['#0a0b0c', '#0a0b0c']);
        expect(paint.styles(later, 31)).toBeNull();
    });
});
