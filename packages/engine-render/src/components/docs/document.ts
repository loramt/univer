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

import type {
    ICustomRange,
    IDisposable,
    IDocDrawingBase,
    IParagraphBorder,
    IScale,
    ITableCell,
    ITableCellBorder,
    Nullable,
} from '@univerjs/core';
import {
    BaselineOffset,
    BooleanNumber,
    CellValueType,
    ColumnSeparatorType,
    DashStyleType,
    DocumentFlavor,
    HorizontalAlign,
    TableAlignmentType,
    TableTextWrapType,
    TabStopAlignment,
    toDisposable,
    VerticalAlign,
    WrapStrategy,
} from '@univerjs/core';
import { Subject } from 'rxjs';
import type {
    IDocumentSkeletonColumn,
    IDocumentSkeletonColumnGroup,
    IDocumentSkeletonColumnGroupColumn,
    IDocumentSkeletonDivide,
    IDocumentSkeletonDrawing,
    IDocumentSkeletonGlyph,
    IDocumentSkeletonLine,
    IDocumentSkeletonPage,
    IDocumentSkeletonRow,
    IDocumentSkeletonSection,
    IDocumentSkeletonTable,
} from '../../basics/i-document-skeleton-cached';
import type { Transform } from '../../basics/transform';
import type { IBoundRectNoAngle } from '../../basics/vector2';
import type { UniverRenderingContext } from '../../context';
import type { Scene } from '../../scene';
import type { ComponentExtension, IDrawInfo, IExtensionConfig } from '../extension';
import type { ICustomDecorationGlyphStyles } from './custom-decoration-paint';
import type { IDocumentRenderBounds, IDocumentsConfig, IPageMarginLayout } from './doc-component';
import type { IDocumentLayoutRenderConfig } from './document-layout-presentation';
import type { DocumentSkeleton } from './layout/doc-skeleton';
import type { IMetafile } from './metafile';
import type { IDocsTableRenderViewport } from './table-render-viewport';
import type { DocumentViewModel } from './view-model/document-view-model';
import { BORDER_TYPE, COLOR_BLACK_RGB } from '../../basics/const';
import { calculateRectRotate, drawLineByBorderType, getRotateOffsetAndFarthestHypotenuse } from '../../basics/draw';
import { DocumentSkeletonPageType, GlyphType, LineType } from '../../basics/i-document-skeleton-cached';
import { VERTICAL_ROTATE_ANGLE } from '../../basics/text-rotation';
import { degToRad, fixLineWidthByScale } from '../../basics/tools';
import { Vector2 } from '../../basics/vector2';
import { DrawingGroupObject } from '../../drawing-group';
import { DocumentsSpanAndLineExtensionRegistry } from '../extension';
import { CustomDecorationPaint } from './custom-decoration-paint';
import { DocComponent } from './doc-component';
import { DOCS_EXTENSION_TYPE } from './doc-extension';
import { Background } from './extensions/background';
import { collectBackgroundGlyphRuns } from './extensions/background-runs';
import { Border } from './extensions/border';
import { FontAndBaseLine } from './extensions/font-and-base-line';
import { Line } from './extensions/line';
import { getTableIdAndSliceIndex } from './layout/block/table';
import { resolveHeaderFooterFieldGlyph } from './layout/header-footer-field';
import { getTextHorizontalScale } from './layout/model/glyph';
import { collectTextBorderBoxes, getTextBorderRoom } from './layout/model/text-border';
import { FontCache } from './layout/shaping-engine/font-cache';
import { getColorStyleForCanvas } from './layout/style/color';
import {
    getCellBorderWidth,
    getRowFirstLeftBorder,
    getTableCellSpacing,
    getTableCellSpacingInsets,
    getTableOuterBorder,
    hasTableCellSpacing,
} from './layout/table-cell-spacing';
import { documentSkeletonTableIterator } from './layout/tools';
import { Liquid } from './liquid';
import { drawEmf, parseEmf } from './metafile';
import { drawPageBorders, getDocumentBorderBands, getDocumentBorderWidth, getTableCellBorderBands } from './page-borders';
import {
    getDocsTableLayoutViewportWidth,
    getDocsTableRenderViewport,
    getDocsTableViewportLeft,
    hasDocsTableHorizontalViewport,
} from './table-render-viewport';
import { DocTextBoxPainter, drawDocTextBoxShape, getDocTextBox, getDocTextBoxFrame } from './text-box';
import { DocumentEditArea } from './view-model/document-view-model';

const DEFAULT_BORDER_COLOR: ITableCellBorder = {
    color: {
        rgb: '#c7c9cc',
    },
};
const TABLE_VIEWPORT_BORDER_CLIP_PADDING = 2;
const TABLE_OVERFLOW_INTERACTION_PADDING = 24;
const CONTINUOUS_LAYOUT_LINE_OVERSCAN = 240;

function getLineTop(line: IDocumentSkeletonLine): number {
    return line.top + (line.marginTop ?? 0) + (line.paddingTop ?? 0);
}

function getVisibleContinuousLineRange(
    lines: IDocumentSkeletonLine[],
    viewportTop: number,
    viewportBottom: number,
    flowTop: number
): { start: number; end: number } {
    const visibleTop = viewportTop - CONTINUOUS_LAYOUT_LINE_OVERSCAN - flowTop;
    const visibleBottom = viewportBottom + CONTINUOUS_LAYOUT_LINE_OVERSCAN - flowTop;
    let low = 0;
    let high = lines.length;

    while (low < high) {
        const middle = (low + high) >>> 1;
        const line = lines[middle];
        const lineBottom = getLineTop(line) + (line.lineHeight ?? 0);
        if (lineBottom < visibleTop) {
            low = middle + 1;
        } else {
            high = middle;
        }
    }
    const start = low;
    high = lines.length;
    while (low < high) {
        const middle = (low + high) >>> 1;
        if (getLineTop(lines[middle]) <= visibleBottom) {
            low = middle + 1;
        } else {
            high = middle;
        }
    }

    return { start, end: low };
}

export interface IPageRenderConfig {
    page: IDocumentSkeletonPage;
    pageLeft: number;
    pageTop: number;
    ctx: UniverRenderingContext;
}

interface IHeaderFooterFieldContext {
    customRanges: ICustomRange[];
    pageNumber: number;
    pageCount: number;
    pageNumberFormat?: string;
    viewModel?: DocumentViewModel;
}

function resolveHeaderFooterFieldGlyphGroup(
    divide: IDocumentSkeletonDivide,
    context: IHeaderFooterFieldContext
): IDocumentSkeletonGlyph[] {
    // Shared page fields can reserve wider labels for fitting. Painting adjusts the
    // current value and alignment while retaining those fitted line breaks.
    const { glyphGroup } = divide;
    let index = divide.st;
    const resolved = glyphGroup.map((glyph) => {
        const result = resolveHeaderFooterFieldGlyph(
            glyph,
            index,
            index + glyph.count - 1,
            context.customRanges,
            context.pageNumber,
            context.pageCount,
            context.pageNumberFormat
        );
        index += glyph.count;
        if (result === glyph && glyph.fieldLayoutContent == null) {
            return glyph;
        }
        const font = glyph.fontStyle?.fontString;
        let widthDelta = -glyph.width;
        const fromFiles = context.viewModel?.getDataModel()?.documentStyle?.documentFlavor === DocumentFlavor.TRADITIONAL;
        if (result.content) {
            // The value of the field is measured as the layout measured the text it laid out: from the font files in
            // a Word document, on the canvas otherwise (a page number in a footer moved 0.00036 pt between systems).
            const size = glyph.fontStyle?.fontSize ?? 0;
            widthDelta = font
                ? (FontCache.measureTextWidth(result.content, font, size, fromFiles) - FontCache.measureTextWidth(glyph.fieldLayoutContent ?? glyph.content, font, size, fromFiles))
                * getTextHorizontalScale(glyph.ts?.sa)
                : 0;
        }
        const width = Math.max(0, glyph.width + widthDelta);
        // the value drawn as wide as the layout measured it, as the text of the glyph was (fontDrawScale)
        const fontDrawScale = fromFiles && glyph.fontStyle?.fontFileMetrics === true && font && result.content
            ? FontCache.getFontFileDrawScale(result.content, font)
            : undefined;
        const { fontDrawScale: _scale, ...rest } = result;
        return {
            ...rest,
            ...(fontDrawScale != null && Math.abs(fontDrawScale - 1) > 1e-6 ? { fontDrawScale } : {}),
            width,
            bBox: { ...glyph.bBox, width: Math.max(0, glyph.bBox.width + widthDelta) },
        };
    });
    if (resolved.every((glyph, i) => glyph === glyphGroup[i])) {
        return glyphGroup;
    }

    const style = divide.parent && context.viewModel?.getParagraph(divide.parent.paragraphIndex)?.paragraphStyle;
    // A tab absorbs changes before its fixed stop; right/center tabs also account for the following field.
    const followingDeltas: number[] = [];
    let followingDelta = 0;
    for (let i = resolved.length - 1; i >= 0; i--) {
        followingDeltas[i] = followingDelta;
        if (resolved[i].glyphType === GlyphType.TAB) {
            followingDelta = 0;
        } else {
            followingDelta += resolved[i].width - glyphGroup[i].width;
        }
    }
    let offset = 0;
    const positioned = resolved.map((glyph, i) => {
        const original = glyphGroup[i];
        let width = glyph.width;
        if (glyph.glyphType === GlyphType.TAB) {
            const tabLeft = divide.left + divide.paddingLeft + original.left;
            const stop = style?.tabStops?.filter((tab) => !tab.clear && tab.offset > tabLeft)
                .sort((a, b) => a.offset - b.offset)[0];
            const alignment = glyph.ts?.positionedTab?.alignment ?? stop?.alignment;
            let alignedDelta = 0;
            if (alignment === TabStopAlignment.END) {
                alignedDelta = followingDeltas[i];
            } else if (alignment === TabStopAlignment.CENTER) {
                alignedDelta = followingDeltas[i] / 2;
            }
            width = Math.max(0, original.width - offset - alignedDelta);
        }
        const result = { ...glyph, left: original.left + offset, width, bBox: { ...glyph.bBox } };
        if (glyph.glyphType === GlyphType.TAB) {
            result.bBox.width = width;
        }
        offset += width - original.width;
        return result;
    });
    let alignmentOffset = 0;
    if (style?.horizontalAlign === HorizontalAlign.RIGHT) {
        alignmentOffset = offset;
    } else if (style?.horizontalAlign === HorizontalAlign.CENTER) {
        alignmentOffset = offset / 2;
    }
    for (const glyph of positioned) {
        glyph.left -= alignmentOffset;
    }
    return positioned;
}

export interface IDocumentOffsetConfig extends IPageMarginLayout {
    docsLeft: number;
    docsTop: number;
    documentTransform: Transform;
}

export function drawSectionColumnSeparators(
    ctx: UniverRenderingContext,
    section: IDocumentSkeletonSection,
    height: number,
    offsetX = 0,
    offsetY = 0
): void {
    if (section.columns.length < 2) {
        return;
    }

    ctx.save();
    ctx.strokeStyle = '#000000';
    ctx.setLineWidthByPrecision(1);
    ctx.beginPath();

    for (const column of section.columns.slice(0, -1)) {
        if (column.separator !== ColumnSeparatorType.BETWEEN_EACH_COLUMN) {
            continue;
        }

        const separatorX = offsetX + column.left + column.width + column.spaceWidth / 2;
        ctx.moveToByPrecision(separatorX, offsetY);
        ctx.lineToByPrecision(separatorX, offsetY + height);
    }

    ctx.stroke();
    ctx.closePath();
    ctx.restore();
}

export interface IDocumentGlyphPaint {
    group?: string;
    transform: readonly [number, number, number, number, number, number];
    draw(context: UniverRenderingContext): void;
}

/** The styles of the borders of Word in the order of their precedence at the same weight (MS-OI29500 2.1.169). */
const WORD_BORDER_STYLES = [
    'single',
    'thick',
    'double',
    'dotted',
    'dashed',
    'dotDash',
    'dotDotDash',
    'triple',
    'thinThickSmallGap',
    'thickThinSmallGap',
    'thinThickThinSmallGap',
    'thinThickMediumGap',
    'thickThinMediumGap',
    'thinThickThinMediumGap',
    'thinThickLargeGap',
    'thickThinLargeGap',
    'thinThickThinLargeGap',
    'wave',
    'doubleWave',
    'dashSmallGap',
    'dashDotStroked',
    'threeDEmboss',
    'threeDEngrave',
    'outset',
    'inset',
];

/** The numbers of the borders of Word, by which their widths weigh where two meet (MS-OI29500 2.1.169). */
const WORD_BORDER_NUMBERS: Record<string, number> = {
    single: 1,
    thick: 2,
    double: 3,
    dotDash: 8,
    dotDotDash: 9,
    triple: 10,
    thinThickSmallGap: 11,
    thickThinSmallGap: 12,
    thinThickThinSmallGap: 13,
    thinThickMediumGap: 14,
    thickThinMediumGap: 15,
    thinThickThinMediumGap: 16,
    thinThickLargeGap: 17,
    thickThinLargeGap: 18,
    thinThickThinLargeGap: 19,
    wave: 20,
    doubleWave: 21,
    dashSmallGap: 22,
    dashDotStroked: 23,
    threeDEmboss: 24,
    threeDEngrave: 25,
    outset: 26,
    inset: 27,
};

export class Documents extends DocComponent {
    private _glyphPaintSink?: (paints: readonly IDocumentGlyphPaint[]) => void;
    private _glyphPaints: IDocumentGlyphPaint[] = [];

    /** Route actual Docs glyph painters into a host's ordered compositor. */
    setGlyphPaintSink(sink: (paints: readonly IDocumentGlyphPaint[]) => void): IDisposable {
        this._glyphPaintSink = sink;
        this.makeDirty(true);
        return toDisposable(() => {
            if (this._glyphPaintSink === sink) {
                this._glyphPaintSink = undefined;
                this._glyphPaints = [];
                this.makeDirty(true);
            }
        });
    }

    /** Most recent glyph frame routed to the host, also used for isolated ink measurement. */
    getGlyphPaints(): readonly IDocumentGlyphPaint[] {
        return this._glyphPaints;
    }

    private readonly _pageRender$ = new Subject<IPageRenderConfig>();

    readonly pageRender$ = this._pageRender$.asObservable();

    private _drawLiquid: Nullable<Liquid> = new Liquid();

    /**
     * The custom decorations of the story being drawn (the body, or the header, footer or note of `_drawHeaderFooter`),
     * painted as they look at this moment: the layout knows nothing of them (custom-decoration-paint.ts).
     */
    private _decorationPaint: CustomDecorationPaint | null = null;

    /** The x of the left edge of the page being drawn (tab leaders are aligned to it, as in Word). */

    private _pageLeft: number | undefined;

    private _inactiveAreaOpacity = 1;
    private _pageFieldContext?: IDocumentsConfig['pageFieldContext'];

    /** The documents of the text boxes drawn on the pages (drawings with a content of their own). */
    private _textBoxes?: DocTextBoxPainter;

    /** The metafiles of the drawings, parsed once. */
    private readonly _metafiles = new Map<string, { source: string; emf: IMetafile | undefined }>();

    constructor(oKey: string, documentSkeleton?: DocumentSkeleton, config?: IDocumentsConfig) {
        super(oKey, documentSkeleton, config);
        this._pageFieldContext = config?.pageFieldContext;

        this._initialDefaultExtension();

        this.makeDirty(true);
    }

    static create(oKey: string, documentSkeleton?: DocumentSkeleton, config?: IDocumentsConfig) {
        return new Documents(oKey, documentSkeleton, config);
    }

    /** The page fields of an embedded document show the numbers of the page of its host it is drawn on. */
    setPageFieldContext(context: IDocumentsConfig['pageFieldContext']): void {
        this._pageFieldContext = context;
    }

    override dispose() {
        this._textBoxes?.dispose();
        this._textBoxes = undefined;
        this._glyphPaintSink = undefined;
        this._glyphPaints = [];
        super.dispose();

        this._pageRender$.complete();
        this._drawLiquid = null;
    }

    getOffsetConfig(): IDocumentOffsetConfig {
        const {
            transform: documentTransform,
            pageLayoutType,
            pageMarginLeft,
            pageMarginTop,
            left: docsLeft,
            top: docsTop,
        } = this;

        return {
            documentTransform,
            pageLayoutType,
            pageMarginLeft,
            pageMarginTop,
            docsLeft,
            docsTop,
        };
    }

    override getEngine() {
        return (this.getScene() as Scene).getEngine();
    }

    override isHit(coord: Vector2): boolean {
        if (super.isHit(coord)) {
            // Keep text editable over behind-text drawings, but let exposed drawing areas receive the pointer.
            const drawingHit = this.getScene()?.getAllObjectsByOrderForPick().some((object) =>
                (object.isDrawingObject || object instanceof DrawingGroupObject) &&
                !object.isInGroup && object.visible && object.evented && object.isHit(coord)
            );
            const skeleton = this.getSkeleton();
            if (drawingHit && skeleton) {
                const node = skeleton.findNodeByCoord(
                    this.getInverseCoord(coord),
                    this.pageLayoutType,
                    this.pageMarginLeft,
                    this.pageMarginTop
                );
                if (node?.isInsideGlyph) {
                    return true;
                }
                // Preserve table padding, borders and controls above drawings behind the document.
                return this._isHitTable(coord);
            }
            return true;
        }

        return this._isHitTable(coord);
    }

    private _isHitTable(coord: Vector2): boolean {
        const skeletonData = this.getSkeleton()?.getSkeletonData();
        if (!skeletonData) {
            return false;
        }

        const localCoord = this.getInverseCoord(coord);
        const { pages, skeHeaders, skeFooters } = skeletonData;
        const unitId = this._getRenderUnitId();
        const { docsLeft } = this.getOffsetConfig();
        return documentSkeletonTableIterator(pages, {
            includeCells: false,
            pageMarginTop: this.pageMarginTop,
            resolveViewport: false,
            skeFooters,
            skeHeaders,
            unitId,
        }).some(({ tableId, tableRect }) => {
            const sourceTableId = getTableIdAndSliceIndex(tableId).tableId;
            const viewport = getDocsTableRenderViewport(unitId, sourceTableId);
            const projectedLeft = hasDocsTableHorizontalViewport(viewport)
                ? getDocsTableViewportLeft(
                    viewport,
                    tableRect.left - (viewport.leadingInsetLeft ?? 0),
                    docsLeft
                )
                : tableRect.left;
            const projectedRight = hasDocsTableHorizontalViewport(viewport)
                ? projectedLeft + viewport.viewportWidth
                : tableRect.right;

            return localCoord.x >= projectedLeft - TABLE_OVERFLOW_INTERACTION_PADDING &&
                localCoord.x <= projectedRight + TABLE_OVERFLOW_INTERACTION_PADDING &&
                localCoord.y >= tableRect.top - TABLE_OVERFLOW_INTERACTION_PADDING &&
                localCoord.y <= tableRect.bottom + TABLE_OVERFLOW_INTERACTION_PADDING;
        });
    }

    changeSkeleton(newSkeleton: DocumentSkeleton) {
        this.setSkeleton(newSkeleton);

        return this;
    }

    /** Editor-only emphasis; standalone and export renderers retain full document colors. */
    setInactiveAreaOpacity(opacity: number): void {
        if (this._inactiveAreaOpacity !== opacity) {
            this._inactiveAreaOpacity = opacity;
            this.makeDirty(true);
        }
    }

    protected override _draw(ctx: UniverRenderingContext, bounds?: IDocumentRenderBounds) {
        this.draw(ctx, bounds);
    }

    override draw(ctx: UniverRenderingContext, bounds?: IDocumentRenderBounds) {
        const skeletonData = this.getSkeleton()?.getSkeletonData();

        if (skeletonData == null || this._drawLiquid == null) {
            return;
        }

        this._glyphPaints = [];
        this._drawLiquid.reset();
        const bodyViewModel = this.getSkeleton()?.getViewModel?.();
        this._decorationPaint = CustomDecorationPaint.of(bodyViewModel);

        const { pages, skeHeaders, skeFooters } = skeletonData;
        const isContinuousLayout = this.getSkeleton()?.getViewModel?.().getDataModel().documentStyle.documentFlavor === DocumentFlavor.MODERN;
        const isTraditionalLayout = this._getDocumentFlavor() === DocumentFlavor.TRADITIONAL;
        const bodyFieldContext = this._getEmbeddedPageFieldContext();
        const dataModel = this.getSkeleton()?.getViewModel?.().getDataModel();
        const sectionBorders = new Map((dataModel?.getBody?.()?.sectionBreaks ?? [])
            .map((section) => [section.sectionId, section.pageBorders]));
        const renderedSections = new Set<string | undefined>();
        const inactiveAreaOpacity = isTraditionalLayout ? this._inactiveAreaOpacity : 1;
        const isEditBody = inactiveAreaOpacity === 1 || this.getSkeleton()?.getViewModel().getEditArea() === DocumentEditArea.BODY;
        const bodyOpacity = isEditBody ? 1 : inactiveAreaOpacity;
        // Header/footer emphasis is painted over the completed content, so
        // overlapping opaque objects retain their original occlusion.
        const headerFooterOpacity = 1;
        const parentScale = this.getParentScale();
        const extensions = this.getExtensionsByOrder();

        for (const extension of extensions) {
            extension.clearCache();
        }

        const backgroundExtension = extensions.find((e) => e.uKey === 'DefaultDocsBackgroundExtension');
        const preTextBackgroundExtensions = extensions.filter((e) => e.type === DOCS_EXTENSION_TYPE.BACKGROUND);
        const glyphExtensionsExcludeBackground = extensions
            .filter((e) => e.type === DOCS_EXTENSION_TYPE.SPAN && e.uKey !== 'DefaultDocsBackgroundExtension');

        // broadcasting the pageTop and pageLeft for each page in the document with multiple pages.
        let pageTop = 0;
        let pageLeft = 0;

        for (let i = 0, len = pages.length; i < len; i++) {
            const page = pages[i];
            this._pageLeft = this._drawLiquid?.x;
            const pageOriginX = this._drawLiquid?.x ?? 0;
            const pageOriginY = this._drawLiquid?.y ?? 0;
            const firstPageInSection = !renderedSections.has(page.sectionId);
            renderedSections.add(page.sectionId);
            const pageBorders = (page.sectionId == null ? undefined : sectionBorders.get(page.sectionId)) ?? dataModel?.documentStyle.pageBorders;
            const {
                marginTop: pagePaddingTop = 0,
                marginBottom: pagePaddingBottom = 0,
                marginLeft: pagePaddingLeft = 0,
                marginRight: pagePaddingRight = 0,
                width: actualWidth,
                height: actualHeight,
                pageWidth,
                headerId,
                footerId,
                renderConfig = {},
                skeTables,
                skeColumnGroups = new Map(),
            } = page;
            const {
                verticalAlign = VerticalAlign.TOP, // Do not make changes, otherwise the document will not render.
                horizontalAlign = HorizontalAlign.LEFT, // Do not make changes, otherwise the document will not render.
                centerAngle: centerAngleDeg = 0,
                vertexAngle: vertexAngleDeg = 0,
                cellValueType,
            } = renderConfig;
            const horizontalOffsetNoAngle = this._horizontalHandler(
                actualWidth,
                pagePaddingLeft,
                pagePaddingRight,
                horizontalAlign,
                vertexAngleDeg,
                centerAngleDeg,
                cellValueType
            );
            const verticalOffsetNoAngle = this._verticalHandler(
                actualHeight,
                pagePaddingTop,
                pagePaddingBottom,
                verticalAlign
            );

            const alignOffsetNoAngle = Vector2.create(horizontalOffsetNoAngle, verticalOffsetNoAngle);
            const centerAngle = degToRad(centerAngleDeg);
            const vertexAngle = degToRad(vertexAngleDeg);
            const finalAngle = vertexAngle - centerAngle;

            if (!isContinuousLayout && this.isSkipByDiffBounds(page, pageTop, pageLeft, bounds)) {
                const { x, y } = this._drawLiquid.translatePage(
                    page,
                    this.pageLayoutType,
                    this.pageMarginLeft,
                    this.pageMarginTop
                );
                pageLeft += x;
                pageTop += y;

                continue;
            }

            const clipsToPhysicalPage = isTraditionalLayout && Number.isFinite(pageWidth) && Number.isFinite(page.pageHeight);
            if (clipsToPhysicalPage) {
                ctx.save();
                ctx.beginPath();
                ctx.rect(this._drawLiquid.x, this._drawLiquid.y, pageWidth, page.pageHeight);
                ctx.clip();
            }

            if (clipsToPhysicalPage && pageBorders?.zOrder === 'back') {
                drawPageBorders(ctx, page, pageBorders, pageLeft, pageTop, firstPageInSection);
            }

            // text boxes behind the text: their shape and content under everything else of the page
            this._drawTextBoxes(ctx, page, pageOriginX, pageOriginY, pages.length, true);

            if (skeTables.size > 0) {
                ctx.save();
                ctx.globalAlpha *= bodyOpacity;
                this._drawTable(
                    ctx,
                    page,
                    skeTables,
                    extensions,
                    backgroundExtension,
                    preTextBackgroundExtensions,
                    glyphExtensionsExcludeBackground,
                    alignOffsetNoAngle,
                    centerAngle,
                    vertexAngle,
                    renderConfig,
                    parentScale,
                    bodyFieldContext
                );
                ctx.restore();
            }

            const headerSkeletonPage = skeHeaders.get(headerId)?.get(page.headerLayoutKey ?? pageWidth);

            const headerAlignOffsetNoAngle = Vector2.create(
                horizontalOffsetNoAngle,
                headerSkeletonPage?.marginTop ?? 0
            );

            if (headerSkeletonPage) {
                this._drawHeaderFooter(
                    headerSkeletonPage,
                    ctx,
                    extensions,
                    backgroundExtension,
                    preTextBackgroundExtensions,
                    glyphExtensionsExcludeBackground,
                    headerAlignOffsetNoAngle,
                    centerAngle,
                    vertexAngle,
                    renderConfig,
                    parentScale,
                    page,
                    true,
                    pages.length,
                    undefined,
                    headerFooterOpacity
                );
            }

            ctx.save();
            ctx.globalAlpha *= bodyOpacity;
            this._startRotation(ctx, finalAngle);

            this._drawBodySections(
                ctx,
                page,
                extensions,
                backgroundExtension,
                preTextBackgroundExtensions,
                glyphExtensionsExcludeBackground,
                alignOffsetNoAngle,
                centerAngle,
                vertexAngle,
                renderConfig,
                parentScale,
                isContinuousLayout,
                pageTop,
                bounds
            );

            if (skeColumnGroups.size > 0) {
                this._drawColumnGroups(
                    ctx,
                    page,
                    skeColumnGroups,
                    extensions,
                    backgroundExtension,
                    preTextBackgroundExtensions,
                    glyphExtensionsExcludeBackground,
                    alignOffsetNoAngle,
                    centerAngle,
                    vertexAngle,
                    renderConfig,
                    parentScale
                );
            }

            this._resetRotation(ctx, finalAngle);
            ctx.restore();

            for (const note of [...page.noteDecorations ?? [], ...page.notes ?? []]) {
                this._drawHeaderFooter(
                    note.page,
                    ctx,
                    extensions,
                    backgroundExtension,
                    preTextBackgroundExtensions,
                    glyphExtensionsExcludeBackground,
                    Vector2.create(horizontalOffsetNoAngle + note.left - page.marginLeft, note.top),
                    centerAngle,
                    vertexAngle,
                    renderConfig,
                    parentScale,
                    page,
                    false,
                    pages.length,
                    'kind' in note
                        ? this.getSkeleton()?.getViewModel().getSnapshot().noteSettings?.[note.noteType ?? 'footnote']?.[note.kind]?.customRanges ?? []
                        : undefined
                );
            }

            const footerSkeletonPage = skeFooters.get(footerId)?.get(page.footerLayoutKey ?? pageWidth);

            if (footerSkeletonPage) {
                const footerAlignOffsetNoAngle = Vector2.create(
                    horizontalOffsetNoAngle,
                    page.pageHeight - footerSkeletonPage?.height - footerSkeletonPage.marginBottom
                );

                this._drawHeaderFooter(
                    footerSkeletonPage,
                    ctx,
                    extensions,
                    backgroundExtension,
                    preTextBackgroundExtensions,
                    glyphExtensionsExcludeBackground,
                    footerAlignOffsetNoAngle,
                    centerAngle,
                    vertexAngle,
                    renderConfig,
                    parentScale,
                    page,
                    false,
                    pages.length,
                    undefined,
                    headerFooterOpacity
                );
            }

            this._drawTextBoxes(ctx, page, pageOriginX, pageOriginY, pages.length, false);

            if (clipsToPhysicalPage) {
                if (pageBorders?.zOrder !== 'back') {
                    drawPageBorders(ctx, page, pageBorders, pageLeft, pageTop, firstPageInSection);
                }
                ctx.restore();
            }

            this._pageRender$.next({
                page,
                pageLeft,
                pageTop,
                ctx,
            });

            const { x, y } = this._drawLiquid.translatePage(
                page,
                this.pageLayoutType,
                this.pageMarginLeft,
                this.pageMarginTop
            );
            pageLeft += x;
            pageTop += y;
        }
        this._glyphPaintSink?.(this._glyphPaints);
    }

    /**
     * The text boxes of a page, its header and its footer (drawings with a content of their own): the shape, then
     * the content laid out in the frame. Those behind the text are drawn first, the others over the page.
     */
    private _drawTextBoxes(
        ctx: UniverRenderingContext,
        page: IDocumentSkeletonPage,
        pageOriginX: number,
        pageOriginY: number,
        pageCount: number,
        behind: boolean
    ): void {
        const skeleton = this.getSkeleton();
        const skeletonData = skeleton?.getSkeletonData();
        if (!skeleton || !skeletonData) {
            return;
        }
        const header = page.headerId ? skeletonData.skeHeaders.get(page.headerId)?.get(page.headerLayoutKey ?? page.pageWidth) : undefined;
        const footer = page.footerId ? skeletonData.skeFooters.get(page.footerId)?.get(page.footerLayoutKey ?? page.pageWidth) : undefined;
        const segments: Array<[Pick<IDocumentSkeletonPage, 'skeDrawings' | 'skeTables'>, number]> = [];
        if (header) {
            segments.push([header, header.marginTop]);
        }
        if (footer) {
            segments.push([footer, page.pageHeight - footer.height - footer.marginBottom]);
        }
        segments.push([page, page.marginTop]);
        // The drawings of a story, with the left and top of the page or cell they are laid out in. A drawing anchored
        // in a table cell is laid out in the cell's page, from where its text starts (CT1 of the twentieth check:
        // the boxes of a cell were not drawn, and their text was missing; caselle-flusso and v3-caselle-flusso).
        const placedDrawings: Array<[IDocumentSkeletonDrawing, number, number, IDocumentSkeletonPage | undefined]> = [];
        const collect = (container: Pick<IDocumentSkeletonPage, 'skeDrawings' | 'skeTables'>, top: number, left: number, anchorPage?: IDocumentSkeletonPage) => {
            for (const drawing of container.skeDrawings?.values() ?? []) {
                placedDrawings.push([drawing, top, left, anchorPage]);
            }
            for (const table of container.skeTables?.values() ?? []) {
                for (const row of table.rows) {
                    for (const cell of row.cells) {
                        if (!cell.isMergedCellCovered) {
                            collect(cell, top + table.top + row.top + cell.marginTop, left + table.left + cell.left + cell.marginLeft);
                        }
                    }
                }
            }
        };
        for (const [segment, segmentTop] of segments) {
            collect(segment, segmentTop, page.marginLeft, page);
        }
        for (const [drawing, segmentTop, segmentLeft, anchorPage] of placedDrawings) {
            const textBox = getDocTextBox(drawing.drawingOrigin);
            const metafile = textBox ? undefined : this._metafileOf(drawing.drawingOrigin);
            if ((!textBox && !metafile) || (drawing.drawingOrigin.behindDoc === BooleanNumber.TRUE) !== behind) {
                continue;
            }
            const frame = getDocTextBoxFrame(drawing, segmentTop, segmentLeft, anchorPage);
            if (frame.left >= page.pageWidth || frame.left + frame.width <= 0 || frame.top >= page.pageHeight || frame.top + frame.height <= 0) {
                // Word draws nothing of a drawing wholly outside the page, its text neither (CT2 of the twenty-first
                // check: W9 of v3-caselle-flusso, placed past the right edge of the page).
                continue;
            }
            const placed = { ...frame, left: frame.left + pageOriginX, top: frame.top + pageOriginY };
            if (metafile) {
                // a Windows metafile, which no browser draws: its records played on the page
                const crop = (drawing.drawingOrigin as { srcRect?: { left?: number; top?: number; right?: number; bottom?: number } }).srcRect;
                drawEmf(ctx, metafile, placed, { crop });
                continue;
            }
            if (!textBox) {
                continue;
            }
            drawDocTextBoxShape(ctx, textBox.shape, placed);
            this._textBoxes ??= new DocTextBoxPainter((key, child) => new Documents(key, child, { pageMarginLeft: 0, pageMarginTop: 0 }));
            // a box of a chain of linked boxes shows the text of the first box of the chain
            const flow = textBox.flow;
            const head = flow
                ? flow.head === drawing.drawingId
                    ? textBox
                    : getDocTextBox(skeleton.getViewModel().getSnapshot().drawings?.[flow.head])
                : undefined;
            this._textBoxes.draw(ctx, drawing.drawingId, textBox, placed, skeleton, {
                pageNumber: page.pageNumber,
                pageNumberFormat: page.pageNumberFormat,
                pageCount,
            }, head);
        }
    }

    /** The parsed EMF of a drawing that has one (drawings[id].metafile, the file in `original`), kept per drawing. */
    private _metafileOf(drawing: IDocDrawingBase): IMetafile | undefined {
        const data = drawing as IDocDrawingBase & { metafile?: unknown; original?: unknown };
        if (data.metafile !== 'emf' || typeof data.original !== 'string') {
            return undefined;
        }
        const cached = this._metafiles.get(data.drawingId);
        if (cached && cached.source === data.original) {
            return cached.emf;
        }
        let emf: IMetafile | undefined;
        try {
            const base64 = data.original.slice(data.original.indexOf(',') + 1);
            const binary = atob(base64);
            const bytes = new Uint8Array(binary.length);
            for (let i = 0; i < binary.length; i++) {
                bytes[i] = binary.charCodeAt(i);
            }
            emf = parseEmf(bytes);
        } catch {
            emf = undefined;
        }
        this._metafiles.set(data.drawingId, { source: data.original, emf });
        return emf;
    }

    private _drawBodySections(
        ctx: UniverRenderingContext,
        page: IDocumentSkeletonPage,
        extensions: ComponentExtension<IDocumentSkeletonGlyph | IDocumentSkeletonLine, DOCS_EXTENSION_TYPE, IBoundRectNoAngle[]>[],
        backgroundExtension: Nullable<ComponentExtension<IDocumentSkeletonGlyph | IDocumentSkeletonLine, DOCS_EXTENSION_TYPE, IBoundRectNoAngle[]>>,
        preTextBackgroundExtensions: ComponentExtension<IDocumentSkeletonGlyph | IDocumentSkeletonLine, DOCS_EXTENSION_TYPE, IBoundRectNoAngle[]>[],
        glyphExtensionsExcludeBackground: ComponentExtension<IDocumentSkeletonGlyph | IDocumentSkeletonLine, DOCS_EXTENSION_TYPE, IBoundRectNoAngle[]>[],
        alignOffsetNoAngle: Vector2,
        centerAngle: number,
        vertexAngle: number,
        renderConfig: IDocumentLayoutRenderConfig,
        parentScale: IScale,
        isContinuousLayout: boolean,
        pageTop: number,
        bounds?: IDocumentRenderBounds
    ): void {
        if (this._drawLiquid == null) {
            return;
        }
        const { sections, marginTop: pagePaddingTop = 0, marginBottom: pagePaddingBottom = 0 } = page;
        const { verticalAlign = VerticalAlign.TOP, wrapStrategy = WrapStrategy.UNSPECIFIED } = renderConfig;
        const isVertical = renderConfig.vertexAngle === VERTICAL_ROTATE_ANGLE && renderConfig.centerAngle === VERTICAL_ROTATE_ANGLE;
        const fieldContext = this._getEmbeddedPageFieldContext();
        const clip = bounds?.glyphClipBound;
        const matrix = clip ? ctx.getTransform() : undefined;
        // Unknown extensions and deferred streams must receive their original complete glyph sequence.
        const canClipGlyphs = this.constructor === Documents && clip && matrix && matrix.a > 0 && matrix.d > 0 && !matrix.b && !matrix.c
            && [clip.top, clip.bottom, matrix.d, matrix.f].every(Number.isFinite)
            && !vertexAngle && !centerAngle && !renderConfig.stackedText && !this._glyphPaintSink
            && renderConfig.useCustomGlyphRenderer !== BooleanNumber.TRUE && renderConfig.paintTextOutline !== BooleanNumber.TRUE
            && !ctx.shadowBlur && !ctx.shadowOffsetX && !ctx.shadowOffsetY
            && (!ctx.filter || ctx.filter === 'none') && ctx.globalCompositeOperation === 'source-over'
            && extensions.every((extension) => [Background, Border, FontAndBaseLine, Line].some((type) => extension.constructor === type));
        const glyphClipTop = canClipGlyphs ? (clip.top - 2 - matrix.f) / matrix.d : undefined;
        const glyphClipBottom = canClipGlyphs ? (clip.bottom + 2 - matrix.f) / matrix.d : undefined;

        for (const [sectionIndex, section] of sections.entries()) {
            const { columns } = section;
            const nextSectionTop = sections
                .slice(sectionIndex + 1)
                .find((candidate) => candidate.top > section.top)
                ?.top;
            const separatorHeight = Math.max(
                0,
                (nextSectionTop ?? page.pageHeight - pagePaddingTop - pagePaddingBottom) - section.top
            );

            this._drawLiquid.translateSave();
            this._drawLiquid.translateSection(section);
            drawSectionColumnSeparators(
                ctx,
                section,
                separatorHeight,
                alignOffsetNoAngle.x,
                alignOffsetNoAngle.y
            );

            for (const column of columns) {
                const { lines } = column;

                this._drawLiquid.translateSave();
                this._drawLiquid.translateColumn(column);

                const linesCount = lines.length;
                const visibleLineRange = isContinuousLayout && bounds != null
                    ? getVisibleContinuousLineRange(
                        lines,
                        bounds.viewBound.top,
                        bounds.viewBound.bottom,
                        pageTop + pagePaddingTop + section.top
                    )
                    : { start: 0, end: linesCount };

                const {
                    alignOffset,
                    rotatedHeight: rotatedHeightStore,
                    rotateTranslateXList: rotateTranslateXListApply,
                    rotateTranslateY,
                } = this._getColumnDrawLayout(page, column, alignOffsetNoAngle);
                if (vertexAngle !== 0) {
                    this._drawLiquid.translate(0, -rotateTranslateY);
                }

                for (let i = visibleLineRange.start; i < visibleLineRange.end; i++) {
                    const line = lines[i];
                    const { divides, type, lineHeight = 0 } = line;

                    if (
                        !isContinuousLayout &&
                        page.pageHeight === Number.POSITIVE_INFINITY &&
                        bounds != null
                    ) {
                        const lineTop = pageTop + pagePaddingTop + section.top + line.top +
                            (line.marginTop ?? 0) + (line.paddingTop ?? 0);
                        const lineBottom = lineTop + lineHeight;
                        const { top, bottom } = bounds.viewBound;
                        if (
                            lineBottom < top - CONTINUOUS_LAYOUT_LINE_OVERSCAN ||
                            lineTop > bottom + CONTINUOUS_LAYOUT_LINE_OVERSCAN
                        ) {
                            continue;
                        }
                    }

                    if (type === LineType.BLOCK) {
                        for (const extension of extensions) {
                            if (extension.type === DOCS_EXTENSION_TYPE.LINE) {
                                extension.extensionOffset = {
                                    alignOffset,
                                    renderConfig,
                                };
                                extension.draw(ctx, parentScale, line);
                            }
                        }
                    } else {
                        this._drawLiquid.translateSave();
                        this._drawLiquid.translateLine(line, true, true);

                        rotateTranslateXListApply && this._drawLiquid.translate(rotateTranslateXListApply[i]); // x axis offset
                        this._drawLineBackground(ctx, page, line, column.width);

                        const divideLength = divides.length;
                        const skipGlyphs = glyphClipTop !== undefined && glyphClipBottom !== undefined
                            && this._isPlainLineOutsideClip(line, this._drawLiquid.y + alignOffset.y, glyphClipTop, glyphClipBottom);

                        for (let i = 0; i < divideLength; i++) {
                            const divide = divides[i];
                            const glyphGroup = fieldContext ? resolveHeaderFooterFieldGlyphGroup(divide, fieldContext) : divide.glyphGroup;

                            this._drawLiquid.translateSave();
                            this._drawLiquid.translateDivide(divide, isVertical && wrapStrategy === WrapStrategy.WRAP, verticalAlign, rotatedHeightStore);
                            // the styles of the custom decorations over its glyphs, as they look now (custom-decoration-paint.ts)
                            const decorations = this._decorationPaint?.styles(glyphGroup, divide.st) ?? null;

                            this._drawGlyphGroupBackgrounds(
                                ctx,
                                parentScale,
                                glyphGroup,
                                lineHeight,
                                alignOffset,
                                centerAngle,
                                vertexAngle,
                                backgroundExtension,
                                preTextBackgroundExtensions,
                                decorations
                            );

                            let textGlyphs = glyphGroup;
                            if (skipGlyphs) {
                                // Later unstyled glyphs inherit the final Canvas text state of this divide.
                                // Dispatch one invisible glyph through the original extensions to retain that state.
                                textGlyphs = [];
                                for (let j = glyphGroup.length - 1; j >= 0; j--) {
                                    if (glyphGroup[j].content) {
                                        textGlyphs = [glyphGroup[j]];
                                        break;
                                    }
                                }
                            }
                            this._drawGlyphGroup(
                                ctx,
                                parentScale,
                                textGlyphs,
                                line,
                                alignOffset,
                                centerAngle,
                                vertexAngle,
                                renderConfig,
                                glyphExtensionsExcludeBackground,
                                { viewBound: bounds?.viewBound } as IDrawInfo,
                                decorations
                            );

                            this._drawLiquid.translateRestore();
                        }

                        this._drawParagraphBorders(ctx, page, line, column.width);
                        this._drawLiquid.translateRestore();
                    }
                }

                this._drawLiquid.translateRestore();
            }

            this._drawLiquid.translateRestore();
        }
    }

    private _isPlainLineOutsideClip(line: IDocumentSkeletonLine, top: number, clipTop: number, clipBottom: number): boolean {
        // Keep backgrounds and paragraph borders on their original path. Only ordinary text ink is culled.
        const baseline = top + line.asc;
        let ascent = Math.max(line.lineHeight, line.contentHeight);
        let descent = ascent;
        for (const divide of line.divides) {
            for (const glyph of divide.glyphGroup) {
                const style = glyph.ts;
                const box = glyph.bBox;
                if ((glyph.glyphType !== GlyphType.LETTER && glyph.glyphType !== GlyphType.WORD)
                    || !style || !glyph.fontStyle?.fontString || !box || glyph.fontStyle.fontSize <= 0
                    || style.pos || (style.va !== undefined && style.va !== BaselineOffset.NORMAL)
                    || style.ul?.s === BooleanNumber.TRUE || style.st?.s === BooleanNumber.TRUE || style.ol?.s === BooleanNumber.TRUE
                    || style.bbl || style.bd || style.textBorder
                    || style.textOutline || style.textFill || style.glow || style.outerShadow
                    || style.fontRenderScale || style.textPaintOffsets?.length || style.customGlyphKey || style.textAdvance
                    || glyph.noteSeparator || glyph.fauxBoldStrokeWidth) {
                    return false;
                }
                ascent = Math.max(ascent, box.aba, box.ba, glyph.fontStyle.fontSize * 2);
                descent = Math.max(descent, box.abd, box.bd, glyph.fontStyle.fontSize * 2);
            }
        }
        return [baseline, ascent, descent].every(Number.isFinite)
            && (baseline + descent < clipTop || baseline - ascent > clipBottom);
    }

    private _getColumnDrawLayout(
        page: IDocumentSkeletonPage,
        column: IDocumentSkeletonColumn,
        alignOffset: Vector2
    ): { alignOffset: Vector2; rotatedHeight: number; rotateTranslateXList: number[] | null; rotateTranslateY: number } {
        const {
            marginTop = 0,
            marginBottom = 0,
            marginLeft = 0,
            marginRight = 0,
            renderConfig = {},
        } = page;
        const {
            verticalAlign = VerticalAlign.TOP,
            horizontalAlign = HorizontalAlign.LEFT,
            centerAngle: centerAngleDeg = 0,
            vertexAngle: vertexAngleDeg = 0,
            wrapStrategy = WrapStrategy.UNSPECIFIED,
            cellValueType,
        } = renderConfig;
        const vertexAngle = degToRad(vertexAngleDeg);
        if (vertexAngle === 0) {
            if (wrapStrategy === WrapStrategy.WRAP &&
                (horizontalAlign !== HorizontalAlign.UNSPECIFIED || cellValueType !== CellValueType.NUMBER)) {
                // Wrapped text retains the cell padding rather than block alignment.
                alignOffset.x = marginLeft;
            }
            return { alignOffset, rotatedHeight: 0, rotateTranslateXList: null, rotateTranslateY: 0 };
        }

        const {
            rotateTranslateXList,
            rotatedHeight,
            rotatedWidth,
            fixOffsetX,
            fixOffsetY,
            rotateTranslateY,
        } = getRotateOffsetAndFarthestHypotenuse(column.lines, column.width, vertexAngle);
        let exceedWidthFix = rotatedWidth;
        if (rotatedHeight > this.height && wrapStrategy !== WrapStrategy.WRAP) {
            if (wrapStrategy === WrapStrategy.OVERFLOW || vertexAngle > 0) {
                exceedWidthFix = this.height / Math.tan(Math.abs(vertexAngle));
            }
        }
        const horizontalOffset = this._horizontalHandler(
            exceedWidthFix,
            marginLeft,
            marginRight,
            horizontalAlign,
            vertexAngleDeg,
            centerAngleDeg
        );
        const verticalOffset = this._verticalHandler(rotatedHeight, marginTop, marginBottom, verticalAlign);
        const isVertical = vertexAngleDeg === VERTICAL_ROTATE_ANGLE && centerAngleDeg === VERTICAL_ROTATE_ANGLE;
        let exceedHeightFix = verticalOffset - fixOffsetY;
        if (rotatedHeight > this.height && !isVertical) {
            if (vertexAngle < 0) {
                exceedHeightFix = this.height - (rotatedHeight + fixOffsetY);
            } else {
                exceedHeightFix = -fixOffsetY;
            }
        }
        return {
            alignOffset: Vector2.create(horizontalOffset + fixOffsetX, exceedHeightFix),
            rotatedHeight,
            rotateTranslateXList,
            rotateTranslateY,
        };
    }

    private _drawGlyphGroup(
        ctx: UniverRenderingContext,
        parentScale: IScale,
        glyphGroup: IDocumentSkeletonGlyph[],
        line: IDocumentSkeletonLine,
        alignOffset: Vector2,
        centerAngle: number,
        vertexAngle: number,
        renderConfig: IDocumentLayoutRenderConfig,
        extensions: ComponentExtension<IDocumentSkeletonGlyph | IDocumentSkeletonLine, DOCS_EXTENSION_TYPE, IBoundRectNoAngle[]>[],
        drawInfo?: IDrawInfo,
        decorations?: Nullable<ICustomDecorationGlyphStyles>
    ): void {
        if (this._drawLiquid == null) {
            return;
        }
        const { asc = 0, lineHeight = 0 } = line;
        const maxLineAscSin = asc * Math.sin(centerAngle);
        const maxLineAscCos = asc * Math.cos(centerAngle);
        if (!centerAngle && !vertexAngle && !renderConfig.stackedText && this._getDocumentFlavor() === DocumentFlavor.TRADITIONAL) {
            this._drawTextBorders(ctx, glyphGroup, asc, alignOffset);
        }

        for (const glyph of glyphGroup) {
            if (!glyph.content) {
                continue;
            }
            const { width: spanWidth, left: spanLeft, xOffset } = glyph;
            const { x, y } = this._drawLiquid;
            const originTranslate = Vector2.create(x, y);
            const centerPoint = Vector2.create(spanWidth / 2, lineHeight / 2);
            const spanStartPoint = calculateRectRotate(
                originTranslate.addByPoint(spanLeft + xOffset, 0),
                centerPoint,
                centerAngle,
                vertexAngle,
                alignOffset
            );
            const spanPointWithFont = renderConfig.stackedText
                ? Vector2.create(
                    spanStartPoint.x + centerPoint.x - glyph.bBox.width / 2,
                    spanStartPoint.y + centerPoint.y + (glyph.bBox.aba - glyph.bBox.abd) / 2
                )
                : calculateRectRotate(
                    originTranslate.addByPoint(spanLeft + maxLineAscSin + xOffset, maxLineAscCos),
                    centerPoint,
                    centerAngle,
                    vertexAngle,
                    alignOffset
                );
            const extensionOffset: IExtensionConfig = {
                originTranslate,
                spanStartPoint,
                spanPointWithFont,
                pageLeft: this._pageLeft,
                centerPoint,
                alignOffset,
                renderConfig,
            };
            const decoration = decorations?.get(glyph);
            if (decoration) {
                extensionOffset.textStyle = { ...glyph.ts, ...decoration };
            }

            this._paintGlyph(ctx, parentScale, glyph, extensionOffset, extensions, drawInfo);
        }
    }

    /**
     * The boxes of the Word character borders (w:bdr) of a line's glyphs, behind their text: around the characters of
     * each run with a border, the room of the border away (layout/model/text-border.ts).
     */
    private _drawTextBorders(ctx: UniverRenderingContext, glyphGroup: IDocumentSkeletonGlyph[], ascent: number, alignOffset: Vector2): void {
        if (this._drawLiquid == null) {
            return;
        }
        const left = this._drawLiquid.x + alignOffset.x;
        const baseline = this._drawLiquid.y + alignOffset.y + ascent;
        for (const box of collectTextBorderBoxes(glyphGroup)) {
            const width = getDocumentBorderWidth(box.border);
            const room = getTextBorderRoom(box.border);
            const position = {
                startX: left + box.left,
                startY: baseline - box.ascent - room,
                endX: left + box.right,
                endY: baseline + box.descent + room,
            };
            const stroke = {
                width: { v: width },
                color: { rgb: box.border.color.rgb === 'auto' ? COLOR_BLACK_RGB : getColorStyleForCanvas(box.border.color) ?? COLOR_BLACK_RGB },
                dashStyle: box.border.dashStyle,
            };
            // The line of each side lies inside the box; the top and bottom ones reach its corners.
            const horizontal = { ...position, startY: position.startY + width / 2, endY: position.endY - width / 2 };
            const vertical = { ...position, startX: position.startX + width / 2, endX: position.endX - width / 2 };
            this._drawBorder(ctx, stroke, BORDER_TYPE.TOP, horizontal);
            this._drawBorder(ctx, stroke, BORDER_TYPE.BOTTOM, horizontal);
            this._drawBorder(ctx, stroke, BORDER_TYPE.LEFT, vertical);
            this._drawBorder(ctx, stroke, BORDER_TYPE.RIGHT, vertical);
        }
    }

    private _paintGlyph(
        context: UniverRenderingContext,
        parentScale: IScale,
        glyph: IDocumentSkeletonGlyph,
        offset: IExtensionConfig,
        extensions: ComponentExtension<IDocumentSkeletonGlyph | IDocumentSkeletonLine, DOCS_EXTENSION_TYPE, IBoundRectNoAngle[]>[],
        drawInfo?: IDrawInfo
    ): void {
        if (!this._glyphPaintSink) {
            for (const extension of extensions) {
                extension.extensionOffset = offset;
                if (drawInfo) {
                    extension.draw(context, parentScale, glyph, [], { ...drawInfo });
                } else {
                    extension.draw(context, parentScale, glyph);
                }
            }
            return;
        }
        const draw = (target: UniverRenderingContext) => {
            const replayOffset = {
                ...offset,
                originTranslate: offset.originTranslate?.clone(),
                spanStartPoint: offset.spanStartPoint?.clone(),
                spanPointWithFont: offset.spanPointWithFont?.clone(),
                centerPoint: offset.centerPoint?.clone(),
                alignOffset: offset.alignOffset?.clone(),
            };
            for (const extension of extensions) {
                const previous = extension.extensionOffset;
                extension.extensionOffset = replayOffset;
                try {
                    extension.draw(target, parentScale, glyph, [], drawInfo ? { ...drawInfo } : undefined);
                } finally {
                    extension.extensionOffset = previous;
                }
            }
        };
        const matrix = context.getTransform();
        this._glyphPaints.push({
            group: glyph.ts?.customGlyphGroup,
            transform: [matrix.a, matrix.b, matrix.c, matrix.d, matrix.e, matrix.f],
            draw,
        });
    }

    private _drawTable(
        ctx: UniverRenderingContext,
        page: IDocumentSkeletonPage,
        skeTables: Map<string, IDocumentSkeletonTable>,
        extensions: ComponentExtension<IDocumentSkeletonGlyph | IDocumentSkeletonLine, DOCS_EXTENSION_TYPE, IBoundRectNoAngle[]>[],
        backgroundExtension: Nullable<ComponentExtension<IDocumentSkeletonGlyph | IDocumentSkeletonLine, DOCS_EXTENSION_TYPE, IBoundRectNoAngle[]>>,
        preTextBackgroundExtensions: ComponentExtension<IDocumentSkeletonGlyph | IDocumentSkeletonLine, DOCS_EXTENSION_TYPE, IBoundRectNoAngle[]>[],
        glyphExtensionsExcludeBackground: ComponentExtension<IDocumentSkeletonGlyph | IDocumentSkeletonLine, DOCS_EXTENSION_TYPE, IBoundRectNoAngle[]>[],
        alignOffsetNoAngle: Vector2,
        centerAngle: number,
        vertexAngle: number,
        renderConfig: IDocumentLayoutRenderConfig,
        parentScale: IScale,
        fieldContext?: IHeaderFooterFieldContext
    ) {
        const drawLiquid = this._drawLiquid;
        if (drawLiquid == null) {
            return;
        }

        const renderUnitId = this._getRenderUnitId();

        for (const [tableId, tableSkeleton] of skeTables) {
            const { top: tableTop, left: tableLeft, rows } = tableSkeleton;
            const sourceTableId = getTableIdAndSliceIndex(tableId).tableId;
            // Printed tables follow paper geometry, independently of editor scrolling and viewport registration.
            const viewport = ctx.__mode === 'printing'
                ? null
                : this._getTableViewport(page, tableSkeleton, renderUnitId, sourceTableId);
            drawLiquid.translateSave();
            drawLiquid.translate(tableLeft, tableTop);

            if (hasDocsTableHorizontalViewport(viewport)) {
                const { x, y } = drawLiquid;
                const clipLeft = x + page.marginLeft - (viewport.leadingInsetLeft ?? 0);
                ctx.save();
                ctx.beginPath();
                ctx.rectByPrecision(
                    clipLeft - TABLE_VIEWPORT_BORDER_CLIP_PADDING,
                    y + page.marginTop - TABLE_VIEWPORT_BORDER_CLIP_PADDING,
                    viewport.viewportWidth + TABLE_VIEWPORT_BORDER_CLIP_PADDING * 2,
                    tableSkeleton.height + TABLE_VIEWPORT_BORDER_CLIP_PADDING * 2
                );
                ctx.closePath();
                ctx.clip();
                drawLiquid.translate(-viewport.scrollLeft, 0);
            }

            this._drawTableCellBackgrounds(ctx, page, tableSkeleton);
            this._drawSpacedTableFrame(ctx, page, tableSkeleton);

            for (const row of rows) {
                const { top: rowTop, cells } = row;
                drawLiquid.translateSave();
                drawLiquid.translate(0, rowTop);

                for (const cell of cells) {
                    const { left: cellLeft } = cell;
                    drawLiquid.translateSave();
                    drawLiquid.translate(cellLeft, 0);

                    if ((cell as IDocumentSkeletonPage & { isMergedCellCovered?: boolean }).isMergedCellCovered) {
                        // A covered cell paints no content of its own, but a page break can cut the merge
                        // it belongs to; the side borders then have to be painted from this page.
                        this._drawTableCellBordersAndBg(ctx, page, cell, false);
                    } else {
                        this._drawTableCell(
                            ctx,
                            page,
                            cell,
                            extensions,
                            backgroundExtension,
                            preTextBackgroundExtensions,
                            glyphExtensionsExcludeBackground,
                            alignOffsetNoAngle,
                            centerAngle,
                            vertexAngle,
                            renderConfig,
                            parentScale,
                            fieldContext
                        );
                    }

                    drawLiquid.translateRestore();
                }

                drawLiquid.translateRestore();
            }

            if (hasDocsTableHorizontalViewport(viewport)) {
                ctx.restore();
            }

            drawLiquid.translateRestore();
        }
    }

    private _drawColumnGroups(
        ctx: UniverRenderingContext,
        page: IDocumentSkeletonPage,
        skeColumnGroups: Map<string, IDocumentSkeletonColumnGroup>,
        extensions: ComponentExtension<IDocumentSkeletonGlyph | IDocumentSkeletonLine, DOCS_EXTENSION_TYPE, IBoundRectNoAngle[]>[],
        backgroundExtension: Nullable<ComponentExtension<IDocumentSkeletonGlyph | IDocumentSkeletonLine, DOCS_EXTENSION_TYPE, IBoundRectNoAngle[]>>,
        preTextBackgroundExtensions: ComponentExtension<IDocumentSkeletonGlyph | IDocumentSkeletonLine, DOCS_EXTENSION_TYPE, IBoundRectNoAngle[]>[],
        glyphExtensionsExcludeBackground: ComponentExtension<IDocumentSkeletonGlyph | IDocumentSkeletonLine, DOCS_EXTENSION_TYPE, IBoundRectNoAngle[]>[],
        alignOffsetNoAngle: Vector2,
        centerAngle: number,
        vertexAngle: number,
        renderConfig: IDocumentLayoutRenderConfig,
        parentScale: IScale
    ) {
        const drawLiquid = this._drawLiquid;
        if (drawLiquid == null) {
            return;
        }

        for (const columnGroup of skeColumnGroups.values()) {
            drawLiquid.translateSave();
            drawLiquid.translate(columnGroup.left, columnGroup.top);

            for (const column of columnGroup.columns) {
                drawLiquid.translateSave();
                drawLiquid.translate(column.left, column.top);
                this._drawNestedPageContent(
                    ctx,
                    page,
                    column.page,
                    extensions,
                    backgroundExtension,
                    preTextBackgroundExtensions,
                    glyphExtensionsExcludeBackground,
                    alignOffsetNoAngle,
                    centerAngle,
                    vertexAngle,
                    renderConfig,
                    parentScale,
                    this._getEmbeddedPageFieldContext()
                );
                drawLiquid.translateRestore();
            }

            drawLiquid.translateRestore();
        }
    }

    private _getEmbeddedPageFieldContext(): IHeaderFooterFieldContext | undefined {
        if (!this._pageFieldContext) {
            return undefined;
        }
        const viewModel = this.getSkeleton()?.getViewModel();
        return viewModel
            ? { ...this._pageFieldContext, customRanges: viewModel.getBody()?.customRanges ?? [], viewModel }
            : undefined;
    }

    private _drawTableCellBackgrounds(
        ctx: UniverRenderingContext,
        page: IDocumentSkeletonPage,
        tableSkeleton: IDocumentSkeletonTable
    ) {
        if (this._drawLiquid == null) {
            return;
        }

        const backgrounds = new Map<string, Array<{ x: number; y: number; width: number; height: number }>>();
        const tableX = this._drawLiquid.x + page.marginLeft;
        const tableY = this._drawLiquid.y + page.marginTop;

        for (const row of tableSkeleton.rows) {
            row.cells.forEach((cell, index) => {
                if ((cell as IDocumentSkeletonPage & { isMergedCellCovered?: boolean }).isMergedCellCovered) {
                    return;
                }

                const cellSource = row.rowSource.tableCells[index];
                if (!cellSource || cellSource.rowSpan === 0 || cellSource.columnSpan === 0) {
                    return;
                }

                const color = cellSource.backgroundColor?.rgb;
                if (!color) {
                    return;
                }

                const rects = backgrounds.get(color) ?? [];
                const insets = getTableCellSpacingInsets(tableSkeleton.tableSource, row.index, index);
                rects.push({
                    x: tableX + cell.left + insets.left,
                    y: tableY + row.top + insets.top,
                    width: Math.max(0, cell.pageWidth - insets.left - insets.right),
                    height: Math.max(0, cell.pageHeight - insets.top - insets.bottom),
                });
                backgrounds.set(color, rects);
            });
        }

        backgrounds.forEach((rects, color) => {
            ctx.save();
            ctx.fillStyle = color;
            ctx.beginPath();
            rects.forEach(({ x, y, width, height }) => {
                rectByPrecisionBounds(ctx, x, y, width, height);
            });
            ctx.fill();
            ctx.closePath();
            ctx.restore();
        });
    }

    private _getTableViewport(
        page: IDocumentSkeletonPage,
        tableSkeleton: IDocumentSkeletonTable,
        unitId: string,
        tableId: string
    ): IDocsTableRenderViewport | null {
        // Word draws a table that opens its cell whole, past the cell's edges: it has no viewport that clips it.
        if (tableSkeleton.opensCell === true && this._getDocumentFlavor() === DocumentFlavor.TRADITIONAL) {
            return null;
        }
        const viewport = getDocsTableRenderViewport(unitId, tableId);
        if (viewport) {
            return viewport;
        }

        const { pageWidth } = page;
        if (!Number.isFinite(pageWidth)) {
            return null;
        }

        const viewportWidth = getDocsTableLayoutViewportWidth(
            page,
            tableSkeleton.left,
            tableSkeleton.tableSource,
            this._getDocumentFlavor()
        );
        if (viewportWidth <= 0 || tableSkeleton.width <= viewportWidth) {
            return null;
        }

        return {
            contentWidth: tableSkeleton.width,
            scrollLeft: 0,
            viewportWidth,
        };
    }

    private _getRenderUnitId(): string {
        const skeleton = this.getSkeleton() as {
            getViewModel?: () => {
                getDataModel?: () => {
                    getUnitId?: () => string;
                };
            };
        } | undefined;
        const viewModel = skeleton?.getViewModel?.();
        const dataModel = viewModel?.getDataModel?.();

        return dataModel?.getUnitId?.() ?? this.oKey;
    }

    private _getDocumentFlavor() {
        const skeleton = this.getSkeleton() as {
            getViewModel?: () => {
                getSnapshot?: () => {
                    documentStyle?: {
                        documentFlavor?: DocumentFlavor;
                    };
                };
            };
        } | undefined;
        const documentFlavor = skeleton?.getViewModel?.()?.getSnapshot?.()?.documentStyle?.documentFlavor;

        return documentFlavor;
    }

    private _drawLineBackground(
        ctx: UniverRenderingContext,
        page: IDocumentSkeletonPage,
        line: IDocumentSkeletonLine,
        width = page.pageWidth - page.marginLeft - page.marginRight,
        left = 0,
        top = 0
    ) {
        const color = line.backgroundColor?.rgb;
        if (!color || this._drawLiquid == null) {
            return;
        }

        let { x, y } = this._drawLiquid;
        const { marginLeft, marginTop } = page;

        x += marginLeft + (left ?? 0);
        y -= line.marginTop;
        y -= line.paddingTop;
        y += marginTop + top;

        ctx.save();
        ctx.fillStyle = color;
        fillRectByPrecisionBounds(
            ctx,
            x,
            y,
            width,
            line.lineHeight
        );
        ctx.restore();
    }

    private _drawParagraphBorders(
        ctx: UniverRenderingContext,
        page: IDocumentSkeletonPage,
        line: IDocumentSkeletonLine,
        width = page.pageWidth - page.marginLeft - page.marginRight,
        left = 0,
        top = 0
    ) {
        const bottomBorder = line.borderBetween ?? line.borderBottom;
        if (
            this._drawLiquid == null ||
            (!line.borderTop && !bottomBorder && !line.borderLeft && !line.borderRight)
        ) {
            return;
        }
        let { x, y } = this._drawLiquid;
        const { marginLeft, marginTop } = page;

        x += marginLeft + (left ?? 0);
        y -= line.marginTop;
        y -= line.paddingTop;
        y += marginTop + top;

        // Word adds 1.5pt of horizontal clearance, even for top/bottom-only paragraph borders.
        // Border spacing reaches the inner edge; Canvas strokes are centered on their path.
        const traditional = this._getDocumentFlavor() === DocumentFlavor.TRADITIONAL;
        const leftWidth = getDocumentBorderWidth(line.borderLeft);
        const rightWidth = getDocumentBorderWidth(line.borderRight);
        const leftOutset = traditional ? 2 + leftWidth / 2 : 0;
        const rightOutset = traditional ? 2 + rightWidth / 2 : 0;
        const borderPaddingLeft = traditional ? line.paragraphBorderPaddingLeft ?? line.paragraphPaddingLeft : line.paragraphPaddingLeft;
        const startX = x + (borderPaddingLeft ?? 0) - (line.borderLeft?.padding ?? 0) - leftOutset;
        const endX = x + width - (line.paragraphPaddingRight ?? 0) + (line.borderRight?.padding ?? 0) + rightOutset;
        const startY = y + line.marginTop + (line.borderTopSpace ?? 0) - (line.borderTop?.padding ?? 0) +
            (traditional ? line.minimumLineLeading ?? 0 : 0);
        const afterSpacing = traditional && line.borderBetween ? line.spaceBelowApply ?? 0 : 0;
        const endY = y + line.lineHeight - line.marginBottom - (line.borderBottomSpace ?? 0) + (bottomBorder?.padding ?? 0) + afterSpacing;
        const drawBorder = (border: IParagraphBorder, type: BORDER_TYPE) => {
            // A border Word does not draw only keeps its distance from the text (w:val="none" with a w:space).
            if ((border.width ?? 1) <= 0) {
                return;
            }
            const stroke = {
                width: { v: border.width ?? 1 },
                color: { rgb: border.color.rgb === 'auto' ? COLOR_BLACK_RGB : getColorStyleForCanvas(border.color) ?? COLOR_BLACK_RGB },
                dashStyle: border.dashStyle,
            };
            if (border.style == null) {
                this._drawBorder(ctx, stroke, type, { startX, startY, endX, endY });
                return;
            }
            const bands = getDocumentBorderBands(border);
            const extent = getDocumentBorderWidth(border);
            const horizontal = type === BORDER_TYPE.TOP || type === BORDER_TYPE.BOTTOM;
            let offset = type === BORDER_TYPE.TOP ? startY - extent : endY;
            if (!horizontal) {
                offset = (type === BORDER_TYPE.LEFT ? startX : endX) - extent / 2;
            }
            for (const [index, width] of bands.entries()) {
                if (index % 2 === 0) {
                    const position = { startX, startY, endX, endY };
                    const center = offset + width / 2;
                    if (type === BORDER_TYPE.TOP) {
                        position.startY = center;
                    } else if (type === BORDER_TYPE.BOTTOM) {
                        position.endY = center;
                    } else if (type === BORDER_TYPE.LEFT) {
                        position.startX = center;
                    } else {
                        position.endX = center;
                    }
                    this._drawBorder(ctx, { ...stroke, width: { v: width } }, type, position);
                }
                offset += width;
            }
        };

        if (line.borderTop) {
            drawBorder(line.borderTop, BORDER_TYPE.TOP);
        }
        if (bottomBorder) {
            drawBorder(bottomBorder, BORDER_TYPE.BOTTOM);
        }
        if (line.borderLeft) {
            drawBorder(line.borderLeft, BORDER_TYPE.LEFT);
        }
        if (line.borderRight) {
            drawBorder(line.borderRight, BORDER_TYPE.RIGHT);
        }
    }

    private _drawGlyphGroupBackgrounds(
        ctx: UniverRenderingContext,
        parentScale: IScale,
        glyphGroup: IDocumentSkeletonGlyph[],
        lineHeight: number,
        alignOffset: Vector2,
        centerAngle: number,
        vertexAngle: number,
        backgroundExtension: Nullable<ComponentExtension<IDocumentSkeletonGlyph | IDocumentSkeletonLine, DOCS_EXTENSION_TYPE, IBoundRectNoAngle[]>>,
        preTextBackgroundExtensions: ComponentExtension<IDocumentSkeletonGlyph | IDocumentSkeletonLine, DOCS_EXTENSION_TYPE, IBoundRectNoAngle[]>[],
        decorations?: Nullable<ICustomDecorationGlyphStyles>
    ) {
        if (this._drawLiquid == null) {
            return;
        }

        // Deferred paint streams retain their original glyph records, including empty background dispatches.
        for (const glyph of preTextBackgroundExtensions.length || this._glyphPaintSink ? glyphGroup : []) {
            if (!glyph.content) {
                continue;
            }

            const { width: spanWidth, left: spanLeft, xOffset } = glyph;
            const { x: translateX, y: translateY } = this._drawLiquid;
            const originTranslate = Vector2.create(translateX, translateY);
            const centerPoint = Vector2.create(spanWidth / 2, lineHeight / 2);
            const spanStartPoint = calculateRectRotate(
                originTranslate.addByPoint(spanLeft + xOffset, 0),
                centerPoint,
                centerAngle,
                vertexAngle,
                alignOffset
            );

            const decoration = decorations?.get(glyph);
            this._paintGlyph(ctx, parentScale, glyph, {
                originTranslate,
                spanStartPoint,
                centerPoint,
                alignOffset,
                ...decoration ? { textStyle: { ...glyph.ts, ...decoration } } : null,
            }, preTextBackgroundExtensions);
        }

        if (!backgroundExtension) {
            return;
        }

        const backgroundRuns = collectBackgroundGlyphRuns(glyphGroup, decorations);

        for (const backgroundRun of backgroundRuns) {
            const { glyph, left: spanLeft, width: spanWidth } = backgroundRun;
            const { x: translateX, y: translateY } = this._drawLiquid;
            const originTranslate = Vector2.create(translateX, translateY);
            const centerPoint = Vector2.create(spanWidth / 2, lineHeight / 2);
            const spanStartPoint = calculateRectRotate(
                originTranslate.addByPoint(spanLeft, 0),
                centerPoint,
                centerAngle,
                vertexAngle,
                alignOffset
            );

            this._paintGlyph(ctx, parentScale, glyph, { spanStartPoint }, [backgroundExtension]);
        }
    }

    // TODO: @JOCS, DRY!!!
    private _drawTableCell(
        ctx: UniverRenderingContext,
        page: IDocumentSkeletonPage,
        cell: IDocumentSkeletonPage,
        extensions: ComponentExtension<IDocumentSkeletonGlyph | IDocumentSkeletonLine, DOCS_EXTENSION_TYPE, IBoundRectNoAngle[]>[],
        backgroundExtension: Nullable<ComponentExtension<IDocumentSkeletonGlyph | IDocumentSkeletonLine, DOCS_EXTENSION_TYPE, IBoundRectNoAngle[]>>,
        preTextBackgroundExtensions: ComponentExtension<IDocumentSkeletonGlyph | IDocumentSkeletonLine, DOCS_EXTENSION_TYPE, IBoundRectNoAngle[]>[],
        glyphExtensionsExcludeBackground: ComponentExtension<IDocumentSkeletonGlyph | IDocumentSkeletonLine, DOCS_EXTENSION_TYPE, IBoundRectNoAngle[]>[],
        alignOffsetNoAngle: Vector2,
        centerAngle: number,
        vertexAngle: number,
        renderConfig: IDocumentLayoutRenderConfig,
        parentScale: IScale,
        fieldContext?: IHeaderFooterFieldContext
    ) {
        if (this._drawLiquid == null) {
            return;
        }
        this._drawTableCellBordersAndBg(ctx, page, cell, false);

        this._drawNestedPageContent(
            ctx,
            page,
            cell,
            extensions,
            backgroundExtension,
            preTextBackgroundExtensions,
            glyphExtensionsExcludeBackground,
            alignOffsetNoAngle,
            centerAngle,
            vertexAngle,
            renderConfig,
            parentScale,
            fieldContext
        );
    }

    private _drawNestedPageContent(
        ctx: UniverRenderingContext,
        parentPage: IDocumentSkeletonPage,
        nestedPage: IDocumentSkeletonPage,
        extensions: ComponentExtension<IDocumentSkeletonGlyph | IDocumentSkeletonLine, DOCS_EXTENSION_TYPE, IBoundRectNoAngle[]>[],
        backgroundExtension: Nullable<ComponentExtension<IDocumentSkeletonGlyph | IDocumentSkeletonLine, DOCS_EXTENSION_TYPE, IBoundRectNoAngle[]>>,
        preTextBackgroundExtensions: ComponentExtension<IDocumentSkeletonGlyph | IDocumentSkeletonLine, DOCS_EXTENSION_TYPE, IBoundRectNoAngle[]>[],
        glyphExtensionsExcludeBackground: ComponentExtension<IDocumentSkeletonGlyph | IDocumentSkeletonLine, DOCS_EXTENSION_TYPE, IBoundRectNoAngle[]>[],
        alignOffsetNoAngle: Vector2,
        centerAngle: number,
        vertexAngle: number,
        renderConfig: IDocumentLayoutRenderConfig,
        parentScale: IScale,
        fieldContext?: IHeaderFooterFieldContext
    ) {
        if (this._drawLiquid == null) {
            return;
        }
        const { sections, marginLeft, marginTop, skeTables } = nestedPage;
        let alignOffset = Vector2.create(alignOffsetNoAngle.x + marginLeft, alignOffsetNoAngle.y + marginTop);
        ctx.save();
        const drawLiquid = this._drawLiquid;
        const { x, y } = this._drawLiquid;
        const { pageWidth, pageHeight } = nestedPage;
        let clipOffset = Vector2.create(parentPage.marginLeft, parentPage.marginTop);
        if (isColumnGroupNestedPage(nestedPage)) {
            clipOffset = alignOffset;
        } else if (parentPage.type === DocumentSkeletonPageType.CELL) {
            clipOffset = alignOffsetNoAngle;
        }
        const clipOrigin = { x: x + clipOffset.x, y: y + clipOffset.y };
        const isVerticalCell = nestedPage.cellTextDirection === 'tbRlV';
        if (isVerticalCell) {
            this._drawLiquid.translateSave();
            this._drawLiquid.translate(-x, -y);
            alignOffset = Vector2.create(clipOrigin.x + pageWidth - marginTop, clipOrigin.y + marginLeft);
            centerAngle = Math.PI / 2;
            vertexAngle = Math.PI / 2;
            renderConfig = { ...renderConfig, centerAngle: 90, vertexAngle: 90 };
        }

        const drawNestedTables = (tables: Map<string, IDocumentSkeletonTable>): void => {
            drawLiquid.translateSave();
            drawLiquid.translate(alignOffset.x, alignOffset.y);
            this._drawTable(
                ctx,
                {
                    ...nestedPage,
                    marginLeft: 0,
                    marginTop: 0,
                },
                tables,
                extensions,
                backgroundExtension,
                preTextBackgroundExtensions,
                glyphExtensionsExcludeBackground,
                Vector2.create(0, 0),
                centerAngle,
                vertexAngle,
                renderConfig,
                parentScale,
                fieldContext
            );
            drawLiquid.translateRestore();
        };
        // Floating tables can extend past their anchor cell into a neighbouring
        // gutter. Preserve ancestor clips without applying that cell's text clip.
        // Word draws a table that opens its cell whole too, past the cell's edges.
        const floatingTables = new Map([...skeTables].filter(([, table]) =>
            nestedPage.type === DocumentSkeletonPageType.CELL && !isVerticalCell &&
            this._getDocumentFlavor() === DocumentFlavor.TRADITIONAL &&
            (table.tableSource.textWrap === TableTextWrapType.WRAP || table.opensCell === true)
        ));
        if (floatingTables.size > 0) {
            drawNestedTables(floatingTables);
        }

        if (shouldClipNestedPageContent(nestedPage)) {
            ctx.beginPath();
            ctx.rectByPrecision(clipOrigin.x, clipOrigin.y, pageWidth, pageHeight);
            ctx.closePath();
            ctx.clip();
        }

        const clippedTables = floatingTables.size > 0
            ? new Map([...skeTables].filter(([id]) => !floatingTables.has(id)))
            : skeTables;
        if (clippedTables.size > 0) {
            drawNestedTables(clippedTables);
        }

        for (const section of sections) {
            const { columns } = section;

            this._drawLiquid.translateSave();
            this._drawLiquid.translateSection(section);

            for (const column of columns) {
                const { lines } = column;

                this._drawLiquid.translateSave();
                this._drawLiquid.translateColumn(column);

                const linesCount = lines.length;

                for (let i = 0; i < linesCount; i++) {
                    const line = lines[i];
                    const { divides, type, lineHeight = 0 } = line;

                    if (type === LineType.BLOCK) {
                        for (const extension of extensions) {
                            if (extension.type === DOCS_EXTENSION_TYPE.LINE) {
                                extension.extensionOffset = {
                                    alignOffset,
                                    renderConfig,
                                };
                                extension.draw(ctx, parentScale, line);
                            }
                        }
                    } else {
                        this._drawLiquid.translateSave();
                        this._drawLiquid.translateLine(line, true, true);
                        this._drawLineBackground(
                            ctx,
                            nestedPage,
                            line,
                            column.width,
                            parentPage.marginLeft,
                            parentPage.marginTop
                        );

                        const divideLength = divides.length;

                        for (let i = 0; i < divideLength; i++) {
                            const divide = divides[i];
                            const glyphGroup = fieldContext
                                ? resolveHeaderFooterFieldGlyphGroup(divide, fieldContext)
                                : divide.glyphGroup;

                            this._drawLiquid.translateSave();
                            this._drawLiquid.translateDivide(divide);
                            // the styles of the custom decorations over its glyphs, as they look now (custom-decoration-paint.ts)
                            const decorations = this._decorationPaint?.styles(glyphGroup, divide.st) ?? null;

                            this._drawGlyphGroupBackgrounds(
                                ctx,
                                parentScale,
                                glyphGroup,
                                lineHeight,
                                alignOffset,
                                centerAngle,
                                vertexAngle,
                                backgroundExtension,
                                preTextBackgroundExtensions,
                                decorations
                            );

                            this._drawGlyphGroup(
                                ctx,
                                parentScale,
                                glyphGroup,
                                line,
                                alignOffset,
                                centerAngle,
                                vertexAngle,
                                renderConfig,
                                glyphExtensionsExcludeBackground,
                                undefined,
                                decorations
                            );

                            this._drawLiquid.translateRestore();
                        }

                        this._drawParagraphBorders(
                            ctx,
                            nestedPage,
                            line,
                            column.width,
                            parentPage.marginLeft,
                            parentPage.marginTop
                        );

                        this._drawLiquid.translateRestore();
                    }
                }

                this._drawLiquid.translateRestore();
            }

            this._drawLiquid.translateRestore();
        }

        if (isVerticalCell) {
            this._drawLiquid.translateRestore();
        }
        ctx.restore();
    }

    private _drawTableCellBordersAndBg(
        ctx: UniverRenderingContext,
        page: IDocumentSkeletonPage,
        cell: IDocumentSkeletonPage,
        drawBackground = true
    ) {
        const { marginLeft, marginTop } = page;
        const { pageWidth, pageHeight } = cell;
        const rowSke = cell.parent as IDocumentSkeletonRow;
        const index = rowSke.cells.indexOf(cell);

        if (index < 0) {
            return;
        }

        const cellSource = rowSke.rowSource.tableCells[index];
        const tableSke = rowSke.parent as IDocumentSkeletonTable | undefined;
        const rowIndexInTable = tableSke?.rows.indexOf(rowSke);
        const rowIndex = rowIndexInTable == null || rowIndexInTable < 0 ? rowSke.index ?? 0 : rowIndexInTable;

        // A cell covered by a vertical merge may also say columnSpan 0, as the Word converter writes every covered
        // cell: it still paints the side borders of the merge that a page break cuts (the pixel review of the
        // Mosaico, page 110: the left cell of a merge of six rows, cut by the page, had no box)
        if (!cellSource || (cellSource.columnSpan === 0 && cellSource.rowSpan !== 0)) {
            return;
        }

        if (this._drawLiquid == null) {
            return;
        }
        let { x, y } = this._drawLiquid;

        x += marginLeft;
        y += marginTop;

        const position = {
            startX: x,
            startY: y,
            endX: x + pageWidth,
            endY: y + pageHeight,
        };

        if (cellSource.rowSpan === 0) {
            this._drawSplitMergedCellBorders(ctx, rowSke, tableSke, index, position, drawBackground, {
                x,
                y,
                pageWidth,
                pageHeight,
            });
            return;
        }
        if (cellSource.columnSpan === 0) {
            return;
        }

        // Draw cell bg.
        if (drawBackground && cellSource.backgroundColor?.rgb) {
            ctx.save();
            ctx.fillStyle = cellSource.backgroundColor.rgb;
            fillRectByPrecisionBounds(ctx, x, y, pageWidth, pageHeight);
            ctx.restore();
        }

        if (tableSke?.tableSource && getTableCellSpacing(tableSke.tableSource, rowSke.index) != null) {
            const insets = getTableCellSpacingInsets(tableSke.tableSource, rowSke.index, index);
            position.startX += Math.min(pageWidth, insets.left);
            position.endX = Math.max(position.startX, position.endX - insets.right);
            position.startY += Math.min(pageHeight, insets.top);
            position.endY = Math.max(position.startY, position.endY - insets.bottom);
            for (const [edge, type] of [['borderTop', BORDER_TYPE.TOP], ['borderBottom', BORDER_TYPE.BOTTOM], ['borderLeft', BORDER_TYPE.LEFT], ['borderRight', BORDER_TYPE.RIGHT]] as const) {
                this._drawBorder(ctx, cellSource[edge] ?? null, type, position);
            }
            return;
        }

        const rightCellSource = this._getTableCellSource(rowSke, index + 1);
        const rowSourceIndex = rowSke.index ?? 0;
        const sourceRows = tableSke?.tableSource?.tableRows;
        const bottomCellSource = tableSke ? this._getTableCellSource(tableSke.rows[rowIndex + 1], index) : undefined;
        // A table split across pages leaves the row that owns a shared horizontal edge on the other
        // page, which would drop the border on the two fragment edges. Fall back to the source table.
        const adjacentCellSource = bottomCellSource ?? sourceRows?.[rowSourceIndex + 1]?.tableCells[index];
        const traditional = this._getDocumentFlavor() === DocumentFlavor.TRADITIONAL;
        // The rows of a vertical merge on this page: Word draws its sides row by row with the borders of each row's
        // cell, and its bottom with that of its last row (UV2 of the twenty-eighth check, the verifier's probe
        // p28-unioni-tagliate: covered cells without borders leave the merge open below its first row).
        const mergeRows = traditional && tableSke && (cellSource.rowSpan ?? 1) > 1
            ? tableSke.rows.slice(rowIndex, rowIndex + (cellSource.rowSpan ?? 1))
            : null;
        const lastMerged = mergeRows && mergeRows.length > 1
            ? mergeRows[mergeRows.length - 1].rowSource.tableCells[index]
            : undefined;
        const bottom = lastMerged?.mergedBorderBottom ?? cellSource.borderBottom;
        const endsPart = traditional && rowIndex + (mergeRows?.length ?? 1) - 1 === (tableSke?.rows.length ?? 1) - 1;
        const bottomBorder = endsPart ? bottom?.tableBottomBorder ?? bottom : bottom;
        // At the bottom of a part of the table, where the cell takes the inside border, Word draws the table's own
        // bottom border and nothing else: the row below opens the next page with the table's top border, an edge of
        // its own (probes tabella-bordi-pagina and tabella-bordi-pagina2 of the bench: a table without a bottom
        // border has no line where a page break divides it, also with a top border).
        const pageEdge = endsPart && bottomCellSource == null;
        const tableEdge = pageEdge && bottom?.tableBottomBorder != null;
        const adjacentTop = tableEdge ? undefined : adjacentCellSource?.borderTop;
        if (mergeRows && mergeRows.length > 1) {
            this._drawMergedCellSides(ctx, mergeRows, index, cellSource, position, tableSke);
        } else {
            this._drawBorder(ctx, this._resolveSharedTableCellBorder(cellSource.borderRight, this._getRowLeftBorder(rightCellSource)), BORDER_TYPE.RIGHT, this._moveVerticalBorder(position, rowSke, tableSke));
        }
        const nextRow = tableSke && (cellSource.rowSpan ?? 1) <= 1 ? tableSke.rows[rowIndex + 1] : undefined;
        if (!this._drawTableCellBottomByParts(ctx, cell, bottomBorder, nextRow, position)) {
            // the edge of a part of the table is not shared with the row on the other page
            const resolved = tableEdge
                ? this._resolveTableCellBorder(bottomBorder)
                : pageEdge
                    ? this._resolveTableCellBorder(bottomBorder, adjacentTop)
                    : this._resolveSharedTableCellBorder(bottomBorder, adjacentTop);
            this._drawBorder(ctx, resolved, BORDER_TYPE.BOTTOM, position);
        }

        if (rowIndex <= 0) {
            const top = cellSource.borderTop;
            const previousCellSource = rowSourceIndex > 0 ? sourceRows?.[rowSourceIndex - 1]?.tableCells[index] : undefined;
            // where the cell takes the inside border, the part opens with the table's own top border and nothing else
            this._drawBorder(
                ctx,
                traditional && top?.tableTopBorder != null
                    ? this._resolveTableCellBorder(top.tableTopBorder)
                    : this._resolveTableCellBorder(top, previousCellSource?.borderBottom),
                BORDER_TYPE.TOP,
                position
            );
        } else if (tableSke) {
            // The preceding row owns shared horizontal edges, but omitted grid
            // columns can leave part of this cell's top without an owner.
            let left = cell.left;
            const right = cell.left + pageWidth;
            const drawExposedTop = (end: number) => {
                if (end > left) {
                    this._drawBorder(ctx, this._resolveTableCellBorder(cellSource.borderTop), BORDER_TYPE.TOP, {
                        ...position,
                        startX: x + left - cell.left,
                        endX: x + end - cell.left,
                    });
                }
            };
            const previous = tableSke.rows[rowIndex - 1];
            for (const [column, above] of previous.cells.entries()) {
                const source = previous.rowSource.tableCells[column];
                if (source?.rowSpan === 0 || source?.columnSpan === 0) {
                    continue;
                }
                // A cell above that draws nothing along its bottom, its border none and the cell below it in its column
                // covered or without a top border, owns no part of the edge: the place a shorter row of tables that Word
                // joins leaves empty after its cells (the verifier's v8-ad-A3: the wider row's top over the part of it
                // that reaches past the row above, GS1 of the twenty-fourth check).
                if (!this._resolveTableCellBorder(source?.borderBottom, rowSke.rowSource.tableCells[column]?.borderTop) &&
                    this._isUndrawnTableCell(source)) {
                    continue;
                }
                drawExposedTop(Math.min(right, above.left));
                left = Math.max(left, above.left + above.pageWidth);
                if (left >= right) {
                    break;
                }
            }
            drawExposedTop(right);
        }

        if (index <= 0 && !(mergeRows && mergeRows.length > 1)) {
            this._drawBorder(ctx, this._resolveTableCellBorder(cellSource.borderLeft), BORDER_TYPE.LEFT, this._moveVerticalBorder(position, rowSke, tableSke));
        }
    }

    /**
     * Where Word 2013 and later draw the vertical borders of a row: the lines of its grid move right by half the row's
     * first left border, so that this border is drawn from the table's edge to the right, and every vertical border is
     * centred on its moved line; a centred or right-aligned table moves left by half or all of the last right border
     * (layout/model/page.ts lays the text of the cells out on the same lines; the probes celle-senza-stile-15 and
     * celle-interne-15 rendered by Word for Windows: borders of 3 pt from the table's edge to the right, inner borders
     * of 3 and 12 pt centred on their lines). The earlier modes and documents not of Word keep their lines.
     */
    private _moveVerticalBorder(
        position: { startX: number; startY: number; endX: number; endY: number },
        row: Nullable<IDocumentSkeletonRow>,
        table: Nullable<IDocumentSkeletonTable>
    ): { startX: number; startY: number; endX: number; endY: number } {
        const cells = row?.rowSource.tableCells;
        if (cells == null || cells.length === 0 || this._getDocumentFlavor() !== DocumentFlavor.TRADITIONAL ||
            this._getCompatibilityMode() < 15 || (table?.tableSource && hasTableCellSpacing(table.tableSource))) {
            return position;
        }
        const last = cells[cells.length - 1];
        const trailing = getCellBorderWidth(last?.borderRight ?? last?.mergedBorderRight);
        const align = table?.tableSource?.align;
        const outerShift = align === TableAlignmentType.CENTER ? trailing / 2 : align === TableAlignmentType.END ? trailing : 0;
        // the rows of the table, to find the cell that starts a merge the row's first cell continues
        const rows = table?.tableSource?.tableRows;
        const index = row?.index ?? 0;
        const first = rows && rows[index]?.tableCells === cells ? getRowFirstLeftBorder(rows, index) : cells[0]?.borderLeft;
        const shift = getCellBorderWidth(first) / 2 - outerShift;
        return shift === 0 ? position : { ...position, startX: position.startX + shift, endX: position.endX + shift };
    }

    /** The compatibility mode of the Word document drawn, 0 where it has none. */
    private _getCompatibilityMode(): number {
        const skeleton = this.getSkeleton() as {
            getViewModel?: () => {
                getSnapshot?: () => {
                    documentStyle?: { compatibilitySettings?: { compatibilityMode?: unknown } };
                };
            };
        } | undefined;
        const mode = Number(skeleton?.getViewModel?.()?.getSnapshot?.()?.documentStyle?.compatibilitySettings?.compatibilityMode);
        return Number.isFinite(mode) ? mode : 0;
    }

    /**
     * The sides of a vertically merged cell on a page, row by row: the first row with the borders of the cell that
     * starts the merge, the others with those of their covered cells (mergedBorderLeft, mergedBorderRight), as Word
     * draws them; the left side only in the first column, as for the other cells.
     */
    private _drawMergedCellSides(
        ctx: UniverRenderingContext,
        rows: IDocumentSkeletonRow[],
        index: number,
        startCell: ITableCell,
        position: { startX: number; startY: number; endX: number; endY: number },
        table?: IDocumentSkeletonTable
    ): void {
        const top = rows[0].top;
        const span = Math.max(1, startCell.columnSpan ?? 1);
        rows.forEach((row, offset) => {
            const source = offset === 0 ? startCell : row.rowSource.tableCells[index];
            const segment = {
                ...position,
                startY: Math.min(position.endY, position.startY + row.top - top),
                endY: offset === rows.length - 1 ? position.endY : Math.min(position.endY, position.startY + row.top - top + row.height),
            };
            if (segment.endY <= segment.startY) {
                return;
            }
            const right = offset === 0 ? startCell.borderRight : source?.mergedBorderRight ?? startCell.borderRight;
            const neighbour = row.rowSource.tableCells[index + span];
            const moved = this._moveVerticalBorder(segment, row, table);
            this._drawBorder(ctx, this._resolveSharedTableCellBorder(right, this._getRowLeftBorder(neighbour)), BORDER_TYPE.RIGHT, moved);
            if (index <= 0) {
                const left = offset === 0 ? startCell.borderLeft : source?.mergedBorderLeft ?? startCell.borderLeft;
                this._drawBorder(ctx, this._resolveTableCellBorder(left), BORDER_TYPE.LEFT, moved);
            }
        });
    }

    private _drawSpacedTableFrame(ctx: UniverRenderingContext, page: IDocumentSkeletonPage, table: IDocumentSkeletonTable): void {
        if (this._drawLiquid == null || !hasTableCellSpacing(table.tableSource)) {
            return;
        }
        const source = { ...table.tableSource, tableRows: table.rows.map((row) => row.rowSource) };
        const borders = {
            top: getTableOuterBorder(source, 'top'),
            bottom: getTableOuterBorder(source, 'bottom'),
            left: getTableOuterBorder(source, 'left'),
            right: getTableOuterBorder(source, 'right'),
        };
        const x = this._drawLiquid.x + page.marginLeft;
        const y = this._drawLiquid.y + page.marginTop;
        const position = {
            startX: x + getCellBorderWidth(borders.left) / 2,
            startY: y + getCellBorderWidth(borders.top) / 2,
            endX: x + table.width - getCellBorderWidth(borders.right) / 2,
            endY: y + table.height - getCellBorderWidth(borders.bottom) / 2,
        };
        for (const [edge, type] of [['top', BORDER_TYPE.TOP], ['bottom', BORDER_TYPE.BOTTOM], ['left', BORDER_TYPE.LEFT], ['right', BORDER_TYPE.RIGHT]] as const) {
            this._drawBorder(ctx, borders[edge] ?? null, type, position);
        }
    }

    /**
     * The bottom edge of a cell without a border of its own over cells of the next row whose top borders differ: each
     * part takes the top border of the cell below it, as Word resolves every pair of cells. A cell that continues a
     * vertical merge of Word over other columns has no top border (the Word converter's joined cells; probe
     * unioni-irregolari of the bench: a merge of columns 2-3 continued by a cell of columns 3-4 has a line under
     * column 2 only). Returns whether it drew the edge.
     */
    private _drawTableCellBottomByParts(
        ctx: UniverRenderingContext,
        cell: IDocumentSkeletonPage,
        bottomBorder: Nullable<ITableCellBorder>,
        nextRow: Nullable<IDocumentSkeletonRow>,
        position: { startX: number; startY: number; endX: number; endY: number }
    ): boolean {
        if (nextRow == null || this._isDrawableTableCellBorder(bottomBorder ?? undefined)) {
            return false;
        }
        const left = cell.left;
        const right = cell.left + cell.pageWidth;
        const parts: { start: number; end: number; border: Nullable<ITableCellBorder> }[] = [];
        for (const [column, below] of nextRow.cells.entries()) {
            const source = nextRow.rowSource.tableCells[column];
            if (!source || source.rowSpan === 0 || source.columnSpan === 0) {
                continue;
            }
            const start = Math.max(left, below.left);
            const end = Math.min(right, below.left + below.pageWidth);
            if (end - start > 0.01) {
                parts.push({ start, end, border: this._resolveSharedTableCellBorder(bottomBorder ?? undefined, source.borderTop) });
            }
        }
        const same = (a: Nullable<ITableCellBorder>, b: Nullable<ITableCellBorder>) =>
            a === b || (a != null && b != null && a.width?.v === b.width?.v && a.color?.rgb === b.color?.rgb && a.dashStyle === b.dashStyle);
        if (parts.length < 2 || parts.every((part) => same(part.border, parts[0].border))) {
            return false;
        }
        for (const part of parts) {
            this._drawBorder(ctx, part.border, BORDER_TYPE.BOTTOM, {
                ...position,
                startX: position.startX + part.start - left,
                endX: position.startX + part.end - left,
            });
        }
        return true;
    }

    private _getTableCellSource(row: Nullable<IDocumentSkeletonRow>, column: number): Nullable<ITableCell> {
        return row?.rowSource.tableCells[column] ?? null;
    }

    /**
     * The left border of a cell in its own row, which the cell on its left shares: for a cell that continues a
     * vertical merge, that of its row (mergedBorderLeft, UV2). The verifier's p29-unioni-lati3, P3 (UV3 of the
     * twenty-ninth check): rows of a merge whose continuations have black sides beside a merge whose continuations have
     * none; Word draws the line between them in every row, the engine only where the right cell had a border of its
     * own, once those rows had a height (VR1).
     */
    private _getRowLeftBorder(cell: Nullable<ITableCell>): ITableCellBorder | undefined {
        return cell?.mergedBorderLeft ?? cell?.borderLeft ?? undefined;
    }

    /**
     * A vertically merged cell is painted once, by the cell that starts the merge. A page break can
     * cut that cell in two, and then the start cell only covers the first page: the covered cells on
     * the following pages have to paint the merge's side borders (and its closing edge) themselves.
     */
    private _drawSplitMergedCellBorders(
        ctx: UniverRenderingContext,
        rowSke: IDocumentSkeletonRow,
        tableSke: IDocumentSkeletonTable | undefined,
        column: number,
        position: { startX: number; startY: number; endX: number; endY: number },
        drawBackground: boolean,
        bounds: { x: number; y: number; pageWidth: number; pageHeight: number }
    ) {
        const tableRows = tableSke?.tableSource?.tableRows;
        const cellSource = rowSke.rowSource.tableCells[column];
        if (!tableRows || !cellSource) {
            return;
        }

        const rowSourceIndex = rowSke.index ?? 0;
        let startRowIndex = rowSourceIndex - 1;
        while (startRowIndex >= 0 && tableRows[startRowIndex]?.tableCells[column]?.rowSpan === 0) {
            startRowIndex -= 1;
        }

        const startCell = startRowIndex >= 0 ? tableRows[startRowIndex]?.tableCells[column] : undefined;
        const rowSpan = startCell?.rowSpan ?? 0;
        // the merge must reach this row: a cell covered by a horizontal merge, under a vertical merge that ended
        // before it, is not part of that merge
        if (!startCell || rowSpan <= 1 || startRowIndex + rowSpan <= rowSourceIndex) {
            return;
        }

        // The page that owns the merge start already paints the whole merged cell box. Repeated
        // header rows are copied from row 0, so compare against the first body row of this page.
        const pageRows = tableSke?.rows ?? [];
        const firstBodyRow = pageRows.find((pageRow) => !pageRow.isRepeatRow) ?? pageRows[0];
        const firstRowInPage = firstBodyRow?.index ?? 0;
        if (startRowIndex >= firstRowInPage) {
            return;
        }

        const { x, y, pageWidth, pageHeight } = bounds;

        if (drawBackground && startCell.backgroundColor?.rgb) {
            ctx.save();
            ctx.fillStyle = startCell.backgroundColor.rgb;
            fillRectByPrecisionBounds(ctx, x, y, pageWidth, pageHeight);
            ctx.restore();
        }

        const nextCellSource = rowSke.rowSource.tableCells[column + 1];

        // Word closes the fragment with the row edge at the page split, including across a merged
        // cell that continues from the previous page, so the top line does not break off there. Its border is the
        // top border of the cell of the merge in that row, which the Word converter keeps on the covered cell
        // (mergedBorderTop), or else that of the cell that starts the merge: a covered cell has no border of its
        // own, and the edge took the default grey line (GB1 of the twenty-seventh check: the Mosaico of Golden Group,
        // page 110, and the probe righe-minime-bordi, page 6, where Word draws the cell's black line).
        if (rowSourceIndex === firstRowInPage) {
            const merged = cellSource.mergedBorderTop;
            const top = merged ?? cellSource.borderTop ?? startCell.borderTop;
            const topBorder = this._getDocumentFlavor() === DocumentFlavor.TRADITIONAL
                ? top?.tableTopBorder ?? top
                : top;
            const previousRowCellSource = tableRows[rowSourceIndex - 1]?.tableCells[column];
            this._drawBorder(
                ctx,
                merged != null
                    ? this._resolveTableCellBorder(topBorder)
                    : this._resolveTableCellBorder(topBorder, previousRowCellSource?.borderBottom),
                BORDER_TYPE.TOP,
                position
            );
        }

        // each row of the merge with the sides and the bottom of its own cell, where the converter gives them (UV2)
        this._drawBorder(
            ctx,
            this._resolveSharedTableCellBorder(cellSource.mergedBorderRight ?? startCell.borderRight, this._getRowLeftBorder(nextCellSource)),
            BORDER_TYPE.RIGHT,
            this._moveVerticalBorder(position, rowSke, tableSke)
        );

        if (rowSourceIndex === startRowIndex + rowSpan - 1) {
            const nextRowCellSource = tableRows[rowSourceIndex + 1]?.tableCells[column];
            this._drawBorder(
                ctx,
                this._resolveSharedTableCellBorder(cellSource.mergedBorderBottom ?? startCell.borderBottom, nextRowCellSource?.borderTop),
                BORDER_TYPE.BOTTOM,
                position
            );
        }

        // Interior vertical edges are owned by the preceding cell's right border.
        if (column <= 0) {
            this._drawBorder(ctx, this._resolveTableCellBorder(cellSource.mergedBorderLeft ?? startCell.borderLeft), BORDER_TYPE.LEFT, this._moveVerticalBorder(position, rowSke, tableSke));
        }
    }

    /**
     * The border of an edge two cells share. In a Word document, where both have one, the one Word draws (MS-OI29500
     * 2.1.169, on ECMA-376 17.4.66): the heavier, its width in eighths of a point times the number of its style
     * (WORD_BORDER_NUMBERS), dotted and dashed weighing 1 whatever their width; at the same weight the style later in
     * Word's list (WORD_BORDER_STYLES); with the same style the darker colour by R + B + 2G, then B + 2G, then G; else
     * the first, the cell above or on the left. The verifier's probes p28-unioni-tagliate, G8 (RE1 of the
     * twenty-eighth check: red borders of 1.5 pt below black ones of 0.5 pt) and p29-bordi-conflitto (RE1 of the
     * twenty-ninth: C3, a double border of 0.5 pt against a single one of 1.5 pt, the same weight, is double in Word;
     * C4, dotted against single of 1.5 pt, single; C8, blue against red of 1.5 pt, red), and the probe re1-stili
     * rendered by Word for Windows (thick against single and dashed against dotted at the same weight: the later style;
     * green 00FF00 against magenta FF00FF: magenta; dotDash and triple by their numbers, not as dashed and single).
     */
    private _resolveSharedTableCellBorder(first?: ITableCellBorder, second?: ITableCellBorder): Nullable<ITableCellBorder> {
        if (this._getDocumentFlavor() !== DocumentFlavor.TRADITIONAL ||
            !this._isDrawableTableCellBorder(first) || !this._isDrawableTableCellBorder(second)) {
            return this._resolveTableCellBorder(first, second);
        }
        const style = (border: ITableCellBorder) => border.wordStyle && WORD_BORDER_STYLES.includes(border.wordStyle)
            ? border.wordStyle
            : border.dashStyle === DashStyleType.DOT ? 'dotted' : border.dashStyle === DashStyleType.DASH ? 'dashed' : 'single';
        // the width of a border of Word in whole twips, as the converter keeps it (WordConversion::borderWidth), in
        // eighths of a point
        const eighths = (border: ITableCellBorder) => Math.ceil(Math.round((border.width?.v ?? 1) * 15) / 2.5 - 1e-6);
        const weight = (border: ITableCellBorder) => {
            const name = style(border);
            return name === 'dotted' || name === 'dashed' ? 1 : eighths(border) * (WORD_BORDER_NUMBERS[name] ?? 1);
        };
        const [a, b] = [weight(first!), weight(second!)];
        if (a !== b) {
            return a > b ? first! : second!;
        }
        const [p, q] = [WORD_BORDER_STYLES.indexOf(style(first!)), WORD_BORDER_STYLES.indexOf(style(second!))];
        if (p !== q) {
            return q > p ? second! : first!;
        }
        const rgb = (border: ITableCellBorder) => {
            const match = /^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(border.color?.rgb ?? '');
            return match ? [1, 2, 3].map((group) => Number.parseInt(match[group], 16)) : [0, 0, 0];
        };
        const [[r1, g1, b1], [r2, g2, b2]] = [rgb(first!), rgb(second!)];
        for (const [x, y] of [[r1 + b1 + 2 * g1, r2 + b2 + 2 * g2], [b1 + 2 * g1, b2 + 2 * g2], [g1, g2]]) {
            if (x !== y) {
                return y < x ? second! : first!;
            }
        }
        return first!;
    }

    private _resolveTableCellBorder(primary?: ITableCellBorder, secondary?: ITableCellBorder): Nullable<ITableCellBorder> {
        if (this._isDrawableTableCellBorder(primary)) {
            return primary!;
        }

        if (this._isDrawableTableCellBorder(secondary)) {
            return secondary!;
        }

        if (primary || secondary) {
            return null;
        }

        return DEFAULT_BORDER_COLOR;
    }

    /** Whether a cell draws no border at all: the empty place before or after the cells of a row (w:gridBefore, w:gridAfter). */
    private _isUndrawnTableCell(cell?: ITableCell): boolean {
        return cell != null && [cell.borderTop, cell.borderBottom, cell.borderLeft, cell.borderRight]
            .every((border) => border != null && !this._isDrawableTableCellBorder(border));
    }

    private _isDrawableTableCellBorder(border?: ITableCellBorder): boolean {
        if (!border) {
            return false;
        }

        const lineWidth = border.width?.v ?? 1;
        const color = border.color?.rgb ?? DEFAULT_BORDER_COLOR.color.rgb!;
        return lineWidth > 0 && color !== 'transparent';
    }

    private _drawBorder(
        ctx: UniverRenderingContext,
        border: Nullable<ITableCellBorder>,
        type: BORDER_TYPE,
        position: { startX: number; startY: number; endX: number; endY: number }
    ) {
        if (!border) {
            return;
        }

        const lineWidth = border.width?.v ?? 1;
        const color = border.color?.rgb ?? DEFAULT_BORDER_COLOR.color.rgb!;
        if (lineWidth <= 0 || color === 'transparent') {
            return;
        }

        // A border of Word of more than one line: its lines across the room it takes (getCellBorderWidth), which the
        // position centres, from the top or the left (probe bordi-doppi: a double border of 0.5 pt is three bands of
        // 0.5 pt, the middle one empty; the order of the lines is the same on every side).
        const bands = this._getDocumentFlavor() === DocumentFlavor.TRADITIONAL ? getTableCellBorderBands(border) : undefined;
        if (bands) {
            const total = bands.reduce((sum, band) => sum + band, 0);
            const centre = type === BORDER_TYPE.TOP
                ? position.startY
                : type === BORDER_TYPE.BOTTOM
                    ? position.endY
                    : type === BORDER_TYPE.LEFT ? position.startX : position.endX;
            let offset = centre - total / 2;
            for (const [index, band] of bands.entries()) {
                if (index % 2 === 0 && band > 0) {
                    const middle = offset + band / 2;
                    const line = { ...position };
                    if (type === BORDER_TYPE.TOP) {
                        line.startY = middle;
                    } else if (type === BORDER_TYPE.BOTTOM) {
                        line.endY = middle;
                    } else if (type === BORDER_TYPE.LEFT) {
                        line.startX = middle;
                    } else {
                        line.endX = middle;
                    }
                    this._drawBorder(ctx, { ...border, wordStyle: undefined, width: { ...border.width, v: band } }, type, line);
                }
                offset += band;
            }
            return;
        }

        ctx.save();
        ctx.setLineWidthByPrecision(lineWidth);
        setDocsBorderDash(ctx, border.dashStyle);
        ctx.strokeStyle = color;
        if (this._getDocumentFlavor() === DocumentFlavor.TRADITIONAL) {
            const { a, b, c, d, e, f } = ctx.getTransform();
            if (b === 0 && c === 0 && a > 0 && d > 0) {
                const horizontal = type === BORDER_TYPE.TOP || type === BORDER_TYPE.BOTTOM;
                const scale = horizontal ? d : a;
                const pixels = Math.max(1, Math.round(lineWidth * scale));
                const offset = (pixels % 2) / 2;
                // Snap ink edges in device space, including fractional viewport
                // translation. Keep the document's border width and cell bounds intact.
                const snapX = (x: number) => {
                    const inkOffset = horizontal ? offset : lineWidth * a / 2;
                    const centerOffset = horizontal ? offset : pixels / 2;
                    return (Math.round(x * a + e - inkOffset) + centerOffset - e) / a;
                };
                const snapY = (y: number) => {
                    const inkOffset = horizontal ? lineWidth * d / 2 : offset;
                    const centerOffset = horizontal ? pixels / 2 : offset;
                    return (Math.round(y * d + f - inkOffset) + centerOffset - f) / d;
                };
                const startX = snapX(type === BORDER_TYPE.RIGHT ? position.endX : position.startX);
                const startY = snapY(type === BORDER_TYPE.BOTTOM ? position.endY : position.startY);
                const endX = horizontal ? snapX(position.endX) : startX;
                const endY = horizontal ? startY : snapY(position.endY);
                ctx.lineWidth = pixels / scale;
                ctx.beginPath();
                ctx.moveTo(startX, startY);
                ctx.lineTo(endX, endY);
                ctx.stroke();
                ctx.closePathByEnv();
                ctx.restore();
                return;
            }
        }
        drawLineByBorderType(ctx, type, 0, position);
        ctx.restore();
    }

    private _drawHeaderFooter(
        page: IDocumentSkeletonPage,
        ctx: UniverRenderingContext,
        extensions: ComponentExtension<IDocumentSkeletonGlyph | IDocumentSkeletonLine, DOCS_EXTENSION_TYPE, IBoundRectNoAngle[]>[],
        backgroundExtension: Nullable<ComponentExtension<IDocumentSkeletonGlyph | IDocumentSkeletonLine, DOCS_EXTENSION_TYPE, IBoundRectNoAngle[]>>,
        preTextBackgroundExtensions: ComponentExtension<IDocumentSkeletonGlyph | IDocumentSkeletonLine, DOCS_EXTENSION_TYPE, IBoundRectNoAngle[]>[],
        glyphExtensionsExcludeBackground: ComponentExtension<IDocumentSkeletonGlyph | IDocumentSkeletonLine, DOCS_EXTENSION_TYPE, IBoundRectNoAngle[]>[],
        alignOffsetNoAngle: Vector2,
        centerAngle: number,
        vertexAngle: number,
        renderConfig: IDocumentLayoutRenderConfig,
        parentScale: IScale,
        parentPage: IDocumentSkeletonPage,
        isHeader = true,
        pageCount = 1,
        customRangesOverride?: ICustomRange[],
        opacity = 1
    ) {
        if (this._drawLiquid == null) {
            return;
        }
        const { sections, skeTables } = page;
        const { y: originY } = this._drawLiquid;
        const skeleton = this.getSkeleton();
        const viewModel = typeof skeleton?.getViewModel === 'function'
            ? skeleton
                .getViewModel()
                .getSelfOrHeaderFooterViewModel(page.segmentId)
            : undefined;
        const customRanges = page.fieldsResolved ? [] : customRangesOverride ?? viewModel?.getBody()?.customRanges ?? [];
        const fieldContext = { customRanges, pageNumber: parentPage.pageNumber, pageCount, pageNumberFormat: parentPage.pageNumberFormat, viewModel };
        // The glyphs of a header, a footer or a note count their offsets in their own story; a page without one (a
        // separator of the notes) has no decorations.
        const bodyDecorationPaint = this._decorationPaint;
        this._decorationPaint = page.segmentId ? CustomDecorationPaint.of(viewModel) : null;

        ctx.save();
        ctx.globalAlpha *= opacity;

        if (skeTables.size > 0) {
            const tablePage = {
                ...page,
                marginLeft: parentPage.marginLeft,
                marginRight: parentPage.marginRight,
                marginTop: isHeader ? page.marginTop : page.marginTop + alignOffsetNoAngle.y,
            };

            this._drawTable(
                ctx,
                tablePage,
                skeTables,
                extensions,
                backgroundExtension,
                preTextBackgroundExtensions,
                glyphExtensionsExcludeBackground,
                alignOffsetNoAngle,
                centerAngle,
                vertexAngle,
                renderConfig,
                parentScale,
                fieldContext
            );
        }

        for (const section of sections) {
            const { columns } = section;

            this._drawLiquid.translateSave();
            this._drawLiquid.translateSection(section);

            for (const column of columns) {
                const { lines } = column;

                this._drawLiquid.translateSave();
                this._drawLiquid.translateColumn(column);

                const linesCount = lines.length;

                const alignOffset = alignOffsetNoAngle;
                // Story alignment already includes its page offset; decoration helpers add marginTop themselves.
                const decorationTop = alignOffset.y - page.marginTop;

                for (let i = 0; i < linesCount; i++) {
                    const line = lines[i];
                    const { divides, type, lineHeight = 0 } = line;

                    if (type === LineType.BLOCK) {
                        for (const extension of extensions) {
                            if (extension.type === DOCS_EXTENSION_TYPE.LINE) {
                                extension.extensionOffset = {
                                    alignOffset,
                                    renderConfig,
                                };
                                extension.draw(ctx, parentScale, line);
                            }
                        }
                    } else {
                        this._drawLiquid.translateSave();
                        this._drawLiquid.translateLine(line, true, true);
                        const { y } = this._drawLiquid;

                        if (!isHeader && page.type !== DocumentSkeletonPageType.NOTE) {
                            if ((y - originY + alignOffset.y + lineHeight) < (parentPage.pageHeight - 100) / 2 + 100) {
                                this._drawLiquid.translateRestore();
                                continue;
                            }
                        }
                        this._drawLineBackground(ctx, page, line, column.width, parentPage.marginLeft, decorationTop);

                        const divideLength = divides.length;

                        for (let i = 0; i < divideLength; i++) {
                            const divide = divides[i];
                            const glyphGroup = resolveHeaderFooterFieldGlyphGroup(divide, fieldContext);

                            this._drawLiquid.translateSave();
                            this._drawLiquid.translateDivide(divide);
                            // the styles of the custom decorations over its glyphs, as they look now (custom-decoration-paint.ts)
                            const decorations = this._decorationPaint?.styles(glyphGroup, divide.st) ?? null;

                            this._drawGlyphGroupBackgrounds(
                                ctx,
                                parentScale,
                                glyphGroup,
                                lineHeight,
                                alignOffset,
                                centerAngle,
                                vertexAngle,
                                backgroundExtension,
                                preTextBackgroundExtensions,
                                decorations
                            );

                            // Draw text\border\lines etc.
                            this._drawGlyphGroup(
                                ctx,
                                parentScale,
                                glyphGroup,
                                line,
                                alignOffset,
                                centerAngle,
                                vertexAngle,
                                renderConfig,
                                glyphExtensionsExcludeBackground,
                                undefined,
                                decorations
                            );

                            this._drawLiquid.translateRestore();
                        }

                        this._drawParagraphBorders(ctx, page, line, column.width, parentPage.marginLeft, decorationTop);

                        this._drawLiquid.translateRestore();
                    }
                }

                this._drawLiquid.translateRestore();
            }

            this._drawLiquid.translateRestore();
        }
        ctx.restore();
        this._decorationPaint = bodyDecorationPaint;
    }

    private _horizontalHandler(
        pageWidth: number,
        pagePaddingLeft: number,
        pagePaddingRight: number,
        horizontalAlign: HorizontalAlign,
        vertexAngleDeg: number = 0,
        centerAngleDeg: number = 0,
        cellValueType: Nullable<CellValueType>
    ) {
        /**
         * In Excel, if horizontal alignment is not specified,
         * rotated text aligns to the right when rotated downwards and aligns to the left when rotated upwards.
         */
        let resolvedHorizontalAlign = horizontalAlign;

        if (resolvedHorizontalAlign === HorizontalAlign.UNSPECIFIED) {
            if (centerAngleDeg === VERTICAL_ROTATE_ANGLE && vertexAngleDeg === VERTICAL_ROTATE_ANGLE) {
                resolvedHorizontalAlign = HorizontalAlign.CENTER;
            } else if ((vertexAngleDeg > 0 && vertexAngleDeg !== VERTICAL_ROTATE_ANGLE) || vertexAngleDeg === -VERTICAL_ROTATE_ANGLE) {
                /**
                 * https://github.com/dream-num/univer-pro/issues/334
                 */
                resolvedHorizontalAlign = HorizontalAlign.RIGHT;
            } else {
                /**
                 * sheet cell type, In a spreadsheet cell, without any alignment settings applied,
                 * text should be left-aligned,
                 * numbers should be right-aligned,
                 * and Boolean values should be center-aligned.
                 */
                if (cellValueType === CellValueType.NUMBER) {
                    resolvedHorizontalAlign = HorizontalAlign.RIGHT;
                } else if (cellValueType === CellValueType.BOOLEAN) {
                    resolvedHorizontalAlign = HorizontalAlign.CENTER;
                } else {
                    resolvedHorizontalAlign = HorizontalAlign.LEFT;
                }
            }
        }

        let offsetLeft = 0;
        if (resolvedHorizontalAlign === HorizontalAlign.CENTER) {
            offsetLeft = (this.width - pageWidth) / 2;
        } else if (resolvedHorizontalAlign === HorizontalAlign.RIGHT) {
            offsetLeft = this.width - pageWidth - pagePaddingRight;
        } else {
            offsetLeft = pagePaddingLeft;
        }

        return offsetLeft;
    }

    private _verticalHandler(
        pageHeight: number,
        pagePaddingTop: number,
        pagePaddingBottom: number,
        verticalAlign: VerticalAlign
    ) {
        let offsetTop = 0;
        if (verticalAlign === VerticalAlign.MIDDLE) {
            offsetTop = (this.height - pageHeight) / 2;
        } else if (verticalAlign === VerticalAlign.TOP) {
            offsetTop = pagePaddingTop;
        } else { // VerticalAlign.UNSPECIFIED follow the same rule as HorizontalAlign.BOTTOM.
            offsetTop = this.height - pageHeight - pagePaddingBottom;
        }

        return offsetTop;
    }

    private _startRotation(ctx: UniverRenderingContext, textAngle: number) {
        ctx.rotate(textAngle || 0);
    }

    private _resetRotation(ctx: UniverRenderingContext, textAngle: number) {
        ctx.rotate(-textAngle || 0);
    }

    private _initialDefaultExtension() {
        DocumentsSpanAndLineExtensionRegistry.getData().forEach((extension) => {
            this.register(extension);
        });
    }
}

function setDocsBorderDash(ctx: UniverRenderingContext, dashStyle?: DashStyleType) {
    if (dashStyle === DashStyleType.DOT) {
        ctx.setLineDash([2]);
        return;
    }

    if (dashStyle === DashStyleType.DASH) {
        ctx.setLineDash([6]);
        return;
    }

    ctx.setLineDash([0]);
}

function isColumnGroupNestedPage(page: IDocumentSkeletonPage): boolean {
    const parent = page.parent as IDocumentSkeletonColumnGroupColumn | undefined;

    return parent?.columnId != null && parent.parent?.columnGroupId != null;
}

function shouldClipNestedPageContent(page: IDocumentSkeletonPage): boolean {
    const parent = page.parent as IDocumentSkeletonColumnGroupColumn | undefined;
    return !isColumnGroupNestedPage(page)
        || parent?.parent?.columnGroupSource.clipContent !== BooleanNumber.FALSE;
}

function fillRectByPrecisionBounds(
    ctx: UniverRenderingContext,
    x: number,
    y: number,
    width: number,
    height: number
) {
    const { scaleX, scaleY } = ctx.getScale();
    const startX = fixLineWidthByScale(x, scaleX);
    const startY = fixLineWidthByScale(y, scaleY);
    const endX = fixLineWidthByScale(x + width, scaleX);
    const endY = fixLineWidthByScale(y + height, scaleY);

    ctx.fillRect(startX, startY, endX - startX, endY - startY);
}

function rectByPrecisionBounds(
    ctx: UniverRenderingContext,
    x: number,
    y: number,
    width: number,
    height: number
) {
    const { scaleX, scaleY } = ctx.getScale();
    const startX = fixLineWidthByScale(x, scaleX);
    const startY = fixLineWidthByScale(y, scaleY);
    const endX = fixLineWidthByScale(x + width, scaleX);
    const endY = fixLineWidthByScale(y + height, scaleY);

    ctx.rect(startX, startY, endX - startX, endY - startY);
}
