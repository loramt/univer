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

import type { IScale } from '@univerjs/core';
import { BaselineOffset, BooleanNumber, TextDecoration } from '@univerjs/core';
import type { IDocumentSkeletonGlyph } from '../../../basics/i-document-skeleton-cached';
import type { IBoundRectNoAngle } from '../../../basics/vector2';
import type { UniverRenderingContext } from '../../../context';
import type { IDrawInfo } from '../../extension';
import type { IDocumentLayoutTextDecoration } from '../document-layout-presentation';
import { COLOR_BLACK_RGB, DEFAULT_OFFSET_SPACING } from '../../../basics/const';
import { calculateRectRotate } from '../../../basics/draw';
import { GlyphType } from '../../../basics/i-document-skeleton-cached';
import { degToRad, getScale } from '../../../basics/tools';
import { Vector2 } from '../../../basics/vector2';
import { DocumentsSpanAndLineExtensionRegistry } from '../../extension';
import { docExtension } from '../doc-extension';
import { getColorStyleForCanvas } from '../layout/style/color';

const UNIQUE_KEY = 'DefaultDocsLineExtension';

const DOC_EXTENSION_Z_INDEX = 40;
export class Line extends docExtension {
    override uKey = UNIQUE_KEY;

    override Z_INDEX = DOC_EXTENSION_Z_INDEX;

    private _preBackgroundColor = '';

    override draw(
        ctx: UniverRenderingContext,
        parentScale: IScale,
        glyph: IDocumentSkeletonGlyph,
        _diff?: IBoundRectNoAngle,
        more?: IDrawInfo
    ) {
        const line = glyph.parent?.parent;
        const { bBox, content } = glyph;
        // the glyph's own style, or the one it is painted with under a custom decoration (custom-decoration-paint.ts)
        const textStyle = this.extensionOffset.textStyle ?? glyph.ts;

        if (line == null || textStyle == null || content === '\r') {
            return;
        }

        const { asc, dsc } = line;
        const { sp: strikeoutPosition, spo, sbo, bd } = bBox;
        const scale = getScale(parentScale);
        const DELTA = 0.5;
        const { ul: underline, st: strikethrough, ol: overline, va: baselineOffset, bbl: bottomBorderLine } = textStyle;

        if (underline) {
            const { ulTop, ulThickness } = bBox;
            if (ulTop != null && ulThickness != null && underline.offset == null &&
                (underline.t == null || underline.t === TextDecoration.SINGLE)) {
                // A Word document: the underline of its face, as thick as the face says, never past the right edge of
                // its line, and under the spaces that end a line only when the document underlines them
                // (w:ulTrailSpace; probe sottolineature-facce of the bench, justified and left-aligned lines)
                const trailing = this._isTrailingSpace(glyph);
                if (!trailing || this._underlinesTrailingSpaces()) {
                    this._drawLine(ctx, glyph, underline, asc + ulTop + ulThickness / 2, scale, 1, more?.viewBound, {
                        thickness: ulThickness,
                        right: this._lineRight(glyph),
                    });
                }
            } else {
                const originY = underline.offsetReference === 'baseline' ? asc : asc + dsc;
                const startY = originY + (underline.offset ?? 0);
                this._drawLine(ctx, glyph, underline, startY, scale, 1, more?.viewBound);
            }
        }

        if (bottomBorderLine) {
            const startY = asc + dsc + 3;
            this._drawLine(ctx, glyph, bottomBorderLine, startY, scale, 2);
        }

        if (strikethrough && bBox.stBottom != null && bBox.stThickness != null &&
            (strikethrough.t == null || strikethrough.t === TextDecoration.SINGLE)) {
            // A Word document: the strikethrough of its face, as thick as the face says, over the baseline of the text,
            // which a script moves
            let center = asc - bBox.stBottom - bBox.stThickness / 2;
            if (baselineOffset === BaselineOffset.SUPERSCRIPT) {
                center -= spo;
            } else if (baselineOffset === BaselineOffset.SUBSCRIPT) {
                center += sbo;
            }
            this._drawLine(ctx, glyph, strikethrough, center, scale, 1, undefined, { thickness: bBox.stThickness });
        } else if (strikethrough) {
            // strikethrough position is the middle of bounding box ascent and descent.
            let startY = asc + bd - strikeoutPosition - DELTA;

            /**
             * --------- superscript strikethrough position -------
             * --------- superscript offset -----------------------
             * --------- baseline           -----------------------
             * --------- subscript strikethrough position ---------
             * --------- subscript offset   -----------------------
             */
            if (baselineOffset === BaselineOffset.SUPERSCRIPT) {
                startY -= spo;
            } else if (baselineOffset === BaselineOffset.SUBSCRIPT) {
                startY += sbo;
            }

            this._drawLine(ctx, glyph, strikethrough, startY, scale);
        }

        if (overline) {
            const startY = -DEFAULT_OFFSET_SPACING - DELTA;

            this._drawLine(ctx, glyph, overline, startY, scale);
        }
    }

    override clearCache() {
        this._preBackgroundColor = '';
    }

    private _drawLine(
        ctx: UniverRenderingContext,
        glyph: IDocumentSkeletonGlyph,
        line: IDocumentLayoutTextDecoration,
        startY: number,
        _scale: number,
        lineWidth = 1,
        viewBound?: IBoundRectNoAngle,
        word?: { thickness: number; right?: number }
    ) {
        let { s: show, cl: colorStyle, t: lineType, c = BooleanNumber.TRUE } = line;

        if (show !== BooleanNumber.TRUE) {
            return;
        }

        if (c == null) {
            c = BooleanNumber.TRUE;
        }

        const {
            originTranslate = Vector2.create(0, 0),
            alignOffset = Vector2.create(0, 0),
            renderConfig = {},
        } = this.extensionOffset;

        const isListMarker = glyph.glyphType === GlyphType.LIST;
        const left = glyph.left + (isListMarker ? glyph.xOffset : 0);
        const width = isListMarker ? glyph.bBox.width : glyph.width;
        const isAccounting = this._isAccounting(lineType);
        if (isAccounting && !this._isFirstAccountingGlyph(glyph)) {
            return;
        }
        const lineLeft = isAccounting ? (viewBound?.left ?? left) : left;
        const lineRight = isAccounting
            ? (viewBound?.right ?? left + width)
            : Math.min(left + width, word?.right ?? Number.POSITIVE_INFINITY);
        if (lineRight <= lineLeft) {
            return;
        }
        const lineAlignOffset = isAccounting ? Vector2.create(0, alignOffset.y) : alignOffset;

        const { centerAngle: centerAngleDeg = 0, vertexAngle: vertexAngleDeg = 0 } = renderConfig;

        ctx.save();

        // translate with precision is handled in moveToByPrecision and lineToByPrecision. NO NEED to do this again!
        // ctx.translateWithPrecision(FIX_ONE_PIXEL_BLUR_OFFSET, FIX_ONE_PIXEL_BLUR_OFFSET);

        const color =
            (c === BooleanNumber.TRUE ? getColorStyleForCanvas(glyph.ts?.cl) : getColorStyleForCanvas(colorStyle)) || COLOR_BLACK_RGB;
        ctx.strokeStyle = color;

        this._setLineType(ctx, lineType ?? TextDecoration.SINGLE, lineWidth);
        if (word) {
            ctx.lineWidth = word.thickness;
            ctx.lineCap = 'butt';
        }

        startY += this._isDouble(lineType) ? -0.8 : 0;

        const centerAngle = degToRad(centerAngleDeg);
        const vertexAngle = degToRad(vertexAngleDeg);
        const start = calculateRectRotate(
            originTranslate.addByPoint(lineLeft, startY),
            Vector2.create(0, 0),
            centerAngle,
            vertexAngle,
            lineAlignOffset
        );
        const end = calculateRectRotate(
            originTranslate.addByPoint(lineRight, startY),
            Vector2.create(0, 0),
            centerAngle,
            vertexAngle,
            lineAlignOffset
        );

        ctx.beginPath();
        ctx.moveTo(start.x, start.y);

        this._drawLineTo(ctx, start.x, end.x, end.y, lineType);
        if (this._isDouble(lineType)) {
            ctx.moveTo(start.x, start.y + 2);
            this._drawLineTo(ctx, start.x, end.x, end.y + 2, lineType);
        }

        ctx.stroke();
        ctx.restore();
    }

    private _drawLineTo(ctx: UniverRenderingContext, startX: number, endX: number, endY: number, lineType?: TextDecoration) {
        if (this._isWave(lineType)) {
            for (let x = startX; x < endX; x++) {
                ctx.lineTo(x, endY + 0.8 * Math.sin(x * 1)); // y + amplitude * frequency
            }
        } else {
            ctx.lineTo(endX, endY);
        }
    }

    private _setLineType(ctx: UniverRenderingContext, style: TextDecoration, lineWidth: number) {
        switch (style) {
            case TextDecoration.SINGLE:
            case TextDecoration.DOUBLE:
            case TextDecoration.SINGLE_ACCOUNTING:
            case TextDecoration.DOUBLE_ACCOUNTING:
                ctx.lineWidth = 1;
                ctx.setLineDash([0]);
                return;
            case TextDecoration.DOTTED:
                ctx.lineWidth = 1;
                ctx.setLineDash([2]);
                return;
            case TextDecoration.DOTTED_HEAVY:
                ctx.lineWidth = 2;
                ctx.setLineDash([2]);
                return;
            case TextDecoration.DASH:
                ctx.lineWidth = 1;
                ctx.setLineDash([3]);
                return;
            case TextDecoration.DASHED_HEAVY:
                ctx.lineWidth = 2;
                ctx.setLineDash([3]);
                return;
            case TextDecoration.DASH_LONG:
                ctx.lineWidth = 1;
                ctx.setLineDash([6]);
                return;
            case TextDecoration.DASH_LONG_HEAVY:
                ctx.lineWidth = 2;
                ctx.setLineDash([6]);
                return;
            case TextDecoration.DOT_DASH:
                ctx.lineWidth = 1;
                ctx.setLineDash([2, 5, 2]);
                return;
            case TextDecoration.DASH_DOT_HEAVY:
                ctx.lineWidth = 2;
                ctx.setLineDash([2, 5, 2]);
                return;
            case TextDecoration.DOT_DOT_DASH:
                ctx.lineWidth = 1;
                ctx.setLineDash([2, 2, 5, 2, 2]);
                return;
            case TextDecoration.DASH_DOT_DOT_HEAVY:
                ctx.lineWidth = 2;
                ctx.setLineDash([2, 2, 5, 2, 2]);
                return;
            case TextDecoration.THICK:
                ctx.lineWidth = 2;
                ctx.setLineDash([0]);
                return;
            case TextDecoration.WAVE:
            case TextDecoration.WAVY_DOUBLE:
                ctx.lineWidth = 1;
                return;
            case TextDecoration.WAVY_HEAVY:
                ctx.lineWidth = 2;
                return;
            default:
                ctx.setLineDash([0]);
                ctx.lineWidth = lineWidth;
        }
    }

    /** The right edge of the line of a glyph, from where its text starts: past it Word draws no underline. */
    private _lineRight(glyph: IDocumentSkeletonGlyph): number | undefined {
        const divide = glyph.parent;
        const right = divide ? divide.width - (divide.paddingLeft ?? 0) : undefined;
        return right != null && Number.isFinite(right) ? right : undefined;
    }

    /** A space with nothing after it on its line but spaces and the end of the paragraph. */
    private _isTrailingSpace(glyph: IDocumentSkeletonGlyph): boolean {
        const isSpace = (content: string) => content === ' ' || content === '\u3000';
        if (!isSpace(glyph.content)) {
            return false;
        }
        const divide = glyph.parent;
        const divides = divide?.parent?.divides ?? (divide ? [divide] : []);
        let after = false;
        for (const each of divides) {
            for (const candidate of each.glyphGroup ?? []) {
                if (candidate === glyph) {
                    after = true;
                } else if (after && candidate.content && !isSpace(candidate.content) &&
                    candidate.content !== '\r' && candidate.content !== '\n') {
                    return false;
                }
            }
        }
        return after;
    }

    /** Whether the document underlines the spaces that end a line (w:ulTrailSpace, given by the converter). */
    private _underlinesTrailingSpaces(): boolean {
        const config = this.extensionOffset.renderConfig as { underlineTrailingSpaces?: BooleanNumber } | undefined;
        return config?.underlineTrailingSpaces === BooleanNumber.TRUE;
    }

    private _isWave(lineType?: TextDecoration): boolean {
        return lineType === TextDecoration.WAVE || lineType === TextDecoration.WAVY_HEAVY || lineType === TextDecoration.WAVY_DOUBLE;
    }

    private _isDouble(lineType?: TextDecoration): boolean {
        return lineType === TextDecoration.DOUBLE || lineType === TextDecoration.WAVY_DOUBLE || lineType === TextDecoration.DOUBLE_ACCOUNTING;
    }

    private _isAccounting(lineType?: TextDecoration): boolean {
        return lineType === TextDecoration.SINGLE_ACCOUNTING || lineType === TextDecoration.DOUBLE_ACCOUNTING;
    }

    private _isFirstAccountingGlyph(glyph: IDocumentSkeletonGlyph): boolean {
        const line = glyph.parent?.parent;
        for (const divide of line?.divides ?? []) {
            for (const candidate of divide.glyphGroup) {
                if (this._isAccounting(candidate.ts?.ul?.t)) {
                    return candidate === glyph;
                }
            }
        }
        return true;
    }
}

DocumentsSpanAndLineExtensionRegistry.add(new Line());
