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

import type { IDocumentStyle, ITable, ITextStyle, Nullable } from '@univerjs/core';
import { BaselineOffset, BooleanNumber, DEFAULT_STYLES, DocumentFlavor } from '@univerjs/core';
import type {
    IDocumentSkeletonBoundingBox,
    IDocumentSkeletonFontStyle,
} from '../../basics/i-document-skeleton-cached';
import { cjk } from '../../basics/cjk-regexp';
import { getFontStyleString } from '../../basics/tools';

interface IFontMetricScaleRule {
    fontFamily: RegExp;
    minFontSize?: number;
    fontString?: RegExp;
    content?: RegExp;
    widthScale?: number;
}

export interface IDocumentCompatibilityPolicy {
    mode: 'modern' | 'traditional' | 'unspecified' | 'drawingml';
    applyDocumentDefaultParagraphStyle: boolean;
    useWordStyleLineHeight: boolean;
    font: {
        metricScaleRules: IFontMetricScaleRule[];
    };
    table: {
        allowImportedTableMarginOverflow: boolean;
    };
}

const MODERN_DOCUMENT_COMPATIBILITY_POLICY: IDocumentCompatibilityPolicy = {
    mode: 'modern',
    applyDocumentDefaultParagraphStyle: true,
    useWordStyleLineHeight: true,
    font: {
        metricScaleRules: [],
    },
    table: {
        allowImportedTableMarginOverflow: false,
    },
};

const TRADITIONAL_DOCUMENT_COMPATIBILITY_POLICY: IDocumentCompatibilityPolicy = {
    mode: 'traditional',
    applyDocumentDefaultParagraphStyle: false,
    useWordStyleLineHeight: true,
    font: {
        metricScaleRules: [
            {
                fontFamily: /^calibri$/i,
                minFontSize: 20,
                fontString: /\bbold\b/i,
                content: /^[\d/]+$/u,
                widthScale: 0.92,
            },
            // Word for Windows draws the Chinese characters of SimSun one em wide, as the font has them (the verifier's
            // v6-fontasia: 13 pairs at 0.9975 em on the grid of 1/600 inch of its PDF); they were 0.97 em here, which
            // a run drawing them with its East Asian font, as Word does, made 0.33 pt a character narrower than Word.
        ],
    },
    table: {
        allowImportedTableMarginOverflow: true,
    },
};

const TRADITIONAL_DOCUMENT_COMPATIBILITY_WITHOUT_FONT_METRIC_SCALE_POLICY: IDocumentCompatibilityPolicy = {
    ...TRADITIONAL_DOCUMENT_COMPATIBILITY_POLICY,
    font: {
        metricScaleRules: [],
    },
};

const UNSPECIFIED_DOCUMENT_COMPATIBILITY_POLICY: IDocumentCompatibilityPolicy = {
    mode: 'unspecified',
    applyDocumentDefaultParagraphStyle: false,
    useWordStyleLineHeight: false,
    font: {
        metricScaleRules: [],
    },
    table: {
        allowImportedTableMarginOverflow: false,
    },
};

const DRAWINGML_COMPATIBILITY_POLICY: IDocumentCompatibilityPolicy = {
    ...UNSPECIFIED_DOCUMENT_COMPATIBILITY_POLICY,
    mode: 'drawingml',
};

export function getDocumentCompatibilityPolicy(
    documentFlavor?: DocumentFlavor,
    fontMetricScaleEnabled = true
): IDocumentCompatibilityPolicy {
    if (documentFlavor === DocumentFlavor.DRAWINGML) {
        return DRAWINGML_COMPATIBILITY_POLICY;
    }
    if (documentFlavor === DocumentFlavor.MODERN) {
        return MODERN_DOCUMENT_COMPATIBILITY_POLICY;
    }

    if (documentFlavor === DocumentFlavor.TRADITIONAL) {
        return fontMetricScaleEnabled
            ? TRADITIONAL_DOCUMENT_COMPATIBILITY_POLICY
            : TRADITIONAL_DOCUMENT_COMPATIBILITY_WITHOUT_FONT_METRIC_SCALE_POLICY;
    }

    return UNSPECIFIED_DOCUMENT_COMPATIBILITY_POLICY;
}

export function applyFontMetricCompatibility(
    content: string,
    fontStyle: IDocumentSkeletonFontStyle,
    bBox: IDocumentSkeletonBoundingBox,
    policy: IDocumentCompatibilityPolicy
): IDocumentSkeletonBoundingBox {
    if (policy.mode === 'drawingml') {
        // PowerPoint's measured advances use eighths of a slide-layout unit.
        return { ...bBox, width: Math.round(bBox.width * 8) / 8 };
    }
    // Canvas quantizes fractional font sizes (10pt Han advances can become 13.330px).
    // Recover the nominal em only for already full-width CJK glyphs; leave proportional
    // glyphs, explicit half-width forms, and their actual ink/vertical metrics unchanged.
    const em = fontStyle.fontSize / 0.75;
    const width = policy.mode === 'traditional' && Array.from(content).length === 1 && cjk.hasCJK(content)
        && Math.abs(bBox.width - em) < 0.01
        ? em
        : bBox.width;
    const fontFamilies = fontStyle.fontFamily
        .split(',')
        .map((item) => item.trim().replace(/^['"]|['"]$/g, ''));

    const rule = policy.font.metricScaleRules.find((rule) =>
        (rule.minFontSize == null || fontStyle.originFontSize >= rule.minFontSize) &&
        (rule.fontString == null || rule.fontString.test(fontStyle.fontString)) &&
        (rule.content == null || rule.content.test(content)) &&
        fontFamilies.some((family) => rule.fontFamily.test(family))
    );

    const adjustedWidth = width * (rule?.widthScale ?? 1);
    let normalLineHeight = bBox.normalLineHeight;
    let lineLeading = bBox.lineLeading;
    if (policy.mode === 'traditional' && /^(?:SimSun|宋体)$/i.test(fontFamilies[0])
        && Math.abs(bBox.ba + bBox.bd - em) < 0.01) {
        // Native Word probes at 7.5, 11, 12 and 16pt add roughly 30% auto-leading
        // to SimSun's one-em box, including Latin text. Retain ink and exact spacing.
        normalLineHeight = Math.max(normalLineHeight ?? 0, em * 1.3);
    }
    if (policy.mode === 'traditional' && /^(?:Microsoft YaHei|微软雅黑)$/i.test(fontFamilies[0])
        && Math.abs((bBox.ba + bBox.bd) / (fontStyle.originFontSize / 0.75) - 2703 / 2048) < 0.001) {
        // Word's single spacing adds leading to YaHei's font box. Isolated native
        // Word probes at 7.5pt and 12pt measure 17.12px and 27.52px baseline advances.
        // Guard the actual font metrics so a missing/substituted font is not inflated.
        // AUTO and AT_LEAST consume this value; keep ink and exact line metrics.
        normalLineHeight = Math.max(normalLineHeight ?? 0, (bBox.ba + bBox.bd) * 1.3);
    }
    if (policy.mode === 'traditional'
        && fontFamilies.some((family) => /^(?:DengXian|等线)$/i.test(family))
        && Math.abs((bBox.ba + bBox.bd) / (fontStyle.originFontSize / 0.75) - 2134 / 2048) < 0.001) {
        // Word uses the same DengXian leading for Latin text and paragraph marks.
        // Inline objects share that line box; retain the actual font and ink metrics.
        const wordLineHeight = (bBox.ba + bBox.bd) * 1.3;
        if ((normalLineHeight ?? 0) < wordLineHeight) {
            normalLineHeight = wordLineHeight;
            lineLeading = wordLineHeight - bBox.ba - bBox.bd;
        }
    }
    if (policy.mode === 'traditional' && /^(?:MS Gothic|ＭＳ ゴシック)$/i.test(fontFamilies[0])
        && Math.abs(bBox.ba + bBox.bd - fontStyle.originFontSize / 0.75) < 0.01) {
        // Word adds auto-leading beyond MS Gothic's one-em font box, for Latin
        // text as well as symbols. Native Word probes at 11pt and 16pt confirm
        // this ratio; leave ink metrics and fixed/minimum line spacing intact.
        normalLineHeight = Math.max(normalLineHeight ?? 0, fontStyle.originFontSize / 0.75 * 83 / 64);
    }
    if (adjustedWidth === bBox.width && normalLineHeight === bBox.normalLineHeight) {
        return bBox;
    }

    return {
        ...bBox,
        width: adjustedWidth,
        ...(normalLineHeight != null ? { normalLineHeight } : {}),
        ...(lineLeading != null ? { lineLeading } : {}),
    };
}

/**
 * The families whose subscripts and superscripts Word sizes at 1331/2048 of the font size: the OS/2 ySubscriptYSize
 * and ySuperscriptYSize of their regular face in Windows 11 (78 of the 129 families installed there, read in the VM
 * of the word-fidelity bench, step 08-apici), as Word 365 sizes them (the verifier's probes v7-apici and v7-apici2:
 * Arial, Calibri, Cambria, Courier New, Garamond, Georgia, Segoe UI, Tahoma, Times New Roman, Verdana, Book Antiqua,
 * Calibri Light, Candara, Century Gothic, Constantia and Trebuchet MS), and Times, Franklin Gothic Book and Open Sans.
 * Documents that are not Word but take the scripts of Word (the modern policy) size them with this list too.
 */
const WORD_SCRIPT_1331_FAMILIES = new Set([
    'arial',
    'arial black',
    'arial narrow',
    'book antiqua',
    'bookman old style',
    'bradley hand itc',
    'calibri',
    'calibri light',
    'cambria',
    'cambria math',
    'candara',
    'candara light',
    'century',
    'century gothic',
    'comic sans ms',
    'consolas',
    'constantia',
    'corbel',
    'corbel light',
    'courier new',
    'ebrima',
    'franklin gothic book',
    'franklin gothic medium',
    'freestyle script',
    'french script mt',
    'gadugi',
    'garamond',
    'georgia',
    'kristen itc',
    'leelawadee',
    'leelawadee ui',
    'leelawadee ui semilight',
    'lucida console',
    'lucida sans unicode',
    'malgun gothic',
    'malgun gothic semilight',
    'microsoft jhenghei',
    'microsoft jhenghei light',
    'microsoft jhenghei ui',
    'microsoft jhenghei ui light',
    'microsoft new tai lue',
    'microsoft phagspa',
    'microsoft sans serif',
    'microsoft tai le',
    'microsoft uighur',
    'microsoft yahei',
    'microsoft yahei light',
    'microsoft yahei ui',
    'microsoft yahei ui light',
    'monotype corsiva',
    'ms outlook',
    'ms reference sans serif',
    'ms reference specialty',
    'mv boli',
    'myanmar text',
    'nirmala text',
    'nirmala text semilight',
    'nirmala ui',
    'nirmala ui semilight',
    'open sans',
    'papyrus',
    'pristina',
    'segoe mdl2 assets',
    'segoe print',
    'segoe script',
    'segoe ui',
    'segoe ui black',
    'segoe ui emoji',
    'segoe ui historic',
    'segoe ui light',
    'segoe ui semibold',
    'segoe ui semilight',
    'segoe ui symbol',
    'segoe ui variable',
    'symbol',
    'tahoma',
    'tempus sans itc',
    'times',
    'times new roman',
    'trebuchet ms',
    'verdana',
    '微软雅黑',
]);

/**
 * The families of Office whose scripts Word documents size at 1331/2048, as WORD_SCRIPT_1331_FAMILIES. Office installs
 * them in a folder of its own that the inventory of Windows did not read: their values are those of the OS/2 tables of
 * the faces Word embeds in its PDFs (the verifier's probes v9-apici-mezzi and v9-apici-grandi, where Word sizes their
 * scripts as this rule says at every size from 6.5 to 72 pt; G1b of the ninth check). Of the 91 families Word embedded
 * in the 314 Word PDFs of the bench, no other one has scripts of 1331/2048 outside the two lists. Only Word documents
 * take them: documents of the modern policy keep three fifths for these faces, as before (MS of the thirteenth check).
 */
const WORD_OFFICE_SCRIPT_1331_FAMILIES = new Set([
    'century schoolbook',
    'gill sans mt',
]);

/**
 * The faces of WORD_SCRIPT_1331_FAMILIES and WORD_OFFICE_SCRIPT_1331_FAMILIES whose OS/2 ySuperscriptYOffset is below a quarter of the em, in units of
 * 2048 (step 08-apici of the bench). Word keeps the OS/2 script size of a face only while that offset, rounded to half
 * points, is at least a quarter of the font size, floored to half points; below, it sizes the scripts at three fifths
 * (WORD_LEGACY_SCRIPT_RATIO). The probe apici-corpi of the bench (Word 365, every half point from 6 to 30 pt): Garamond
 * at 12, 14, 16, 18, 18.5, 20 pt… has scripts of three fifths and at 6 to 11.5, 12.5, 13, 15… of 1331/2048, while
 * Arial, Book Antiqua, Calibri Light, Century Gothic, Cambria and Georgia keep 1331/2048 at all 49 sizes, as the rule
 * says (G1 of the eighth check). Gill Sans MT (424, from the face Word embeds in its PDFs) has in the verifier's probe
 * v9-apici-mezzi scripts of 1331/2048 at 7.5, 8.5, 9.5, 11.5 and 13.5 pt and of three fifths at 10.5, 12.5 and 14.5 pt
 * and above, as the rule says (G1b of the ninth check).
 */
const WORD_SCRIPT_LOW_SUPERSCRIPT_OFFSETS = new Map([
    ['arial black', 439],
    ['book antiqua', 496],
    ['bookman old style', 488],
    ['bradley hand itc', 500],
    ['cambria', 503],
    ['cambria math', 503],
    ['franklin gothic medium', 502],
    ['french script mt', 215],
    ['garamond', 469],
    ['gill sans mt', 424],
    ['lucida console', 469],
    ['lucida sans unicode', 496],
    ['monotype corsiva', 493],
    ['ms reference specialty', 0],
    ['mv boli', 0],
]);

/**
 * The OS/2 ySuperscriptYOffset and ySubscriptYOffset, in units of 2048, of the bold, italic and bold italic faces that
 * GDI gives Word where they are not those of the regular face of WORD_SCRIPT_OS2_OFFSETS (and of
 * WORD_SCRIPT_LOW_SUPERSCRIPT_OFFSETS), as the VM of the bench read them (step 09, 30/11): Word takes the script
 * metrics of the face it draws. A variant the family lacks takes the face Word draws it with (Garamond bold italic,
 * the bold slanted). The probe apici-grandi-corpi of the bench: Garamond bold and italic keep scripts of 1331/2048 or
 * of three fifths by the quarter of their own faces, 465 and 460, at 49 sizes of 49 (the regular 469 got 8 wrong).
 */
const WORD_SCRIPT_FACE_OS2_OFFSETS = new Map<string, readonly (readonly [number, number] | null)[]>([
    // [bold, italic, bold italic]
    ['book antiqua', [[496, 173], [496, 200], [523, 200]]],
    ['bookman old style', [[475, 153], [488, 152], [488, 153]]],
    ['century gothic', [[530, 133], [530, 134], [530, 130]]],
    ['consolas', [[976, 286], null, [976, 286]]],
    ['ebrima', [[977, 287], null, [977, 287]]],
    ['garamond', [[465, 179], [460, 176], [465, 179]]],
    ['microsoft yahei', [[582, 182], null, [582, 182]]],
    ['microsoft yahei ui', [[582, 182], null, [582, 182]]],
    ['segoe print', [[609, 223], null, [609, 223]]],
    ['segoe script', [[535, 173], null, [535, 173]]],
    ['segoe ui black', [null, [539, 168], [539, 168]]],
]);

/** The OS/2 script offsets of the face of a run, of WORD_SCRIPT_FACE_OS2_OFFSETS, or undefined for the regular face. */
function getWordFaceScriptOffsets(family: string, textStyle: Nullable<ITextStyle>): readonly [number, number] | undefined {
    const variant = (textStyle?.bl === BooleanNumber.TRUE ? 1 : 0) + (textStyle?.it === BooleanNumber.TRUE ? 2 : 0);
    return variant === 0 ? undefined : WORD_SCRIPT_FACE_OS2_OFFSETS.get(family)?.[variant - 1] ?? undefined;
}

/** The size of Word's scripts in faces without valid script metrics, of the font size. */
const WORD_LEGACY_SCRIPT_RATIO = 0.6;

/**
 * The OS/2 ySuperscriptYOffset and ySubscriptYOffset of the regular face of the families whose scripts Word sizes from
 * their OS/2 table, in units of 2048, as the VM of the bench read them (Windows 11 build 26200, step 08-apici of
 * 28/11; Century Schoolbook and Gill Sans MT from the faces Word embeds in its PDFs, rule 71, without their subscript).
 */
const WORD_SCRIPT_OS2_OFFSETS = new Map<string, readonly [number, number | null]>([
    ['aptos', [717, 154]],
    ['aptos display', [717, 154]],
    ['aptos narrow', [717, 154]],
    ['arial', [977, 283]],
    ['arial black', [439, 130]],
    ['arial narrow', [523, 147]],
    ['book antiqua', [496, 184]],
    ['bookman old style', [488, 163]],
    ['bradley hand itc', [500, 193]],
    ['calibri', [976, 286]],
    ['calibri light', [976, 286]],
    ['cambria', [503, 156]],
    ['cambria math', [503, 156]],
    ['candara', [928, 293]],
    ['candara light', [716, 153]],
    ['century', [527, 135]],
    ['century gothic', [530, 138]],
    ['comic sans ms', [928, 293]],
    ['consolas', [977, 287]],
    ['constantia', [976, 286]],
    ['corbel', [976, 286]],
    ['corbel light', [976, 286]],
    ['courier new', [865, 285]],
    ['ebrima', [977, 283]],
    ['franklin gothic medium', [502, 136]],
    ['freestyle script', [928, 293]],
    ['french script mt', [215, 412]],
    ['gadugi', [977, 283]],
    ['garamond', [469, 189]],
    ['georgia', [542, 155]],
    ['kristen itc', [928, 293]],
    ['leelawadee', [977, 283]],
    ['leelawadee ui', [977, 283]],
    ['leelawadee ui semilight', [977, 283]],
    ['lucida console', [469, 163]],
    ['lucida sans unicode', [496, 163]],
    ['malgun gothic', [700, 285]],
    ['malgun gothic semilight', [700, 285]],
    ['microsoft jhenghei', [977, 287]],
    ['microsoft jhenghei light', [700, 285]],
    ['microsoft jhenghei ui', [977, 287]],
    ['microsoft jhenghei ui light', [700, 285]],
    ['microsoft new tai lue', [977, 283]],
    ['microsoft phagspa', [977, 283]],
    ['microsoft sans serif', [977, 283]],
    ['microsoft tai le', [977, 283]],
    ['microsoft uighur', [976, 286]],
    ['microsoft yahei', [581, 182]],
    ['microsoft yahei light', [977, 283]],
    ['microsoft yahei ui', [581, 182]],
    ['microsoft yahei ui light', [977, 283]],
    ['ms outlook', [928, 293]],
    ['ms reference sans serif', [928, 293]],
    ['ms reference specialty', [0, 0]],
    ['mv boli', [0, 0]],
    ['myanmar text', [977, 283]],
    ['nirmala text', [977, 283]],
    ['nirmala text semilight', [977, 283]],
    ['nirmala ui', [977, 283]],
    ['nirmala ui semilight', [977, 283]],
    ['palatino linotype', [560, 0]],
    ['papyrus', [977, 283]],
    ['pristina', [928, 293]],
    ['segoe mdl2 assets', [977, 283]],
    ['segoe print', [614, 224]],
    ['segoe script', [534, 173]],
    ['segoe ui', [977, 283]],
    ['segoe ui black', [977, 283]],
    ['segoe ui emoji', [977, 283]],
    ['segoe ui historic', [977, 283]],
    ['segoe ui light', [977, 283]],
    ['segoe ui semibold', [977, 283]],
    ['segoe ui semilight', [977, 283]],
    ['segoe ui symbol', [977, 283]],
    ['sylfaen', [580, 0]],
    ['symbol', [928, 293]],
    ['tahoma', [928, 293]],
    ['tempus sans itc', [634, 213]],
    ['times new roman', [928, 293]],
    ['trebuchet ms', [928, 293]],
    ['verdana', [928, 293]],
    ['century schoolbook', [527, null]],
    ['gill sans mt', [424, null]],
]);

/** The script size of a face of WORD_SCRIPT_1331_FAMILIES at a font size, of the font size. */
function getWord1331ScriptRatio(family: string, fontSize: number, textStyle?: Nullable<ITextStyle>): number {
    const low = WORD_SCRIPT_LOW_SUPERSCRIPT_OFFSETS.get(family);
    const face = low == null ? undefined : getWordFaceScriptOffsets(family, textStyle);
    // the threshold of the face Word draws, which may be above the quarter (Book Antiqua bold italic, 523)
    const offset = face ? face[0] : low;
    if (offset != null) {
        const halfPoints = Math.round(fontSize * 2);
        if (Math.round(halfPoints * offset / 2048) < Math.floor(halfPoints / 4)) {
            return WORD_LEGACY_SCRIPT_RATIO;
        }
    }
    return 1331 / 2048;
}

/** The first family of a run, without quotes. */
function getRunFamily(textStyle: ITextStyle): string {
    return (textStyle.ff || DEFAULT_STYLES.ff).split(',')[0].trim().replace(/^['"]|['"]$/g, '');
}

/**
 * The size Word gives the scripts of a family, of the font size, and whether it takes them from the face's OS/2 table
 * (its script offsets then count too, getWordScriptOffsets), or undefined for a face without Word script metrics.
 */
function getWordScriptSize(
    family: string,
    fontSize: number,
    policy?: IDocumentCompatibilityPolicy,
    textStyle?: Nullable<ITextStyle>
): { ratio: number; os2: boolean } | undefined {
    if (/^(?:SimSun|宋体|DengXian|等线|PMingLiU)$/i.test(family)) {
        return { ratio: 0.5, os2: false };
    }
    if (WORD_SCRIPT_1331_FAMILIES.has(family.toLowerCase()) ||
        (policy?.mode === 'traditional' && WORD_OFFICE_SCRIPT_1331_FAMILIES.has(family.toLowerCase()))) {
        const ratio = getWord1331ScriptRatio(family.toLowerCase(), fontSize, textStyle);
        return { ratio, os2: ratio !== WORD_LEGACY_SCRIPT_RATIO };
    }
    if (/^Aptos(?: Display| Narrow)?$/i.test(family)) {
        return { ratio: 1229 / 2048, os2: true };
    }
    if (/^Palatino Linotype$/i.test(family)) {
        return { ratio: 1230 / 2048, os2: true };
    }
    if (/^Sylfaen$/i.test(family)) {
        return { ratio: 1220 / 2048, os2: true };
    }
    if (/^Gungsuh$/i.test(family)) {
        return { ratio: 665 / 1024, os2: true };
    }
    if (/^(?:MS Mincho|HGS明朝E)$/i.test(family)) {
        // Word uses its legacy script scale for these faces despite their OS/2 size.
        return { ratio: WORD_LEGACY_SCRIPT_RATIO, os2: false };
    }
    // shortcut: unverified faces retain existing metrics until their Word script metrics are available, but
    // their size is rounded to half-points as Word rounds it for every font.
    return undefined;
}

/**
 * The ascent and the descent (shares of the em) Word aligns the scripts of these faces to, where they are not those of
 * the face's line (font-metrics.json of Gianna): measured in Word 365, probe apici-facce of the bench (12 faces at every
 * half point from 6 to 40 pt) with apici-corpi and apici-grandi-corpi for Arial. A superscript of Arial or Times New
 * Roman reaches the top of the em, not the ascent of its line (0.938 and 0.934): Arial 174 raises of 208 as Word, 31
 * with the line's ascent, at most half a point off where it was 2 pt at 50 pt and above (AP1 of the twenty-third check);
 * Times New Roman 59 of 75 (17), and its subscripts drop by its descent 0.204, not 0.216 of its line (52 of 75, 42);
 * Segoe UI raises by an ascent of 1.074, not 1.079 (56 of 75, 46). The other faces keep those of their lines (Calibri,
 * Candara, Constantia, Corbel, Consolas, Tahoma and Verdana as Word in 90% of the sizes); Courier New and Trebuchet MS
 * follow no ascent and stay as they are.
 */
/**
 * The grid of Word's PDF for the offsets of scripts, in units per inch. Word moves a script by whole half points, and
 * its PDF puts the offset on a grid of 1/600 inch, a half rounded up: three half points are 13/600 inch (1.56 pt, not
 * 1.5), five 21/600 (2.52 pt), nine 38/600 (4.56 pt). Measured in Word 365: every offset of the probes apici-facce,
 * apici-corpi and apici-grandi-corpi of the bench and the verifier's v7-apici and v7-apici2 that falls on the grid
 * (3746 of 3884, the others are glyphs measured at other heights) is a whole number of half points so rounded; with
 * half points alone a subscript of Times New Roman at 22.5 pt dropped 1.5 pt, where Word's drops 1.56.
 */
const WORD_PDF_UNITS_PER_INCH = 600;

const WORD_SCRIPT_ALIGNMENT = new Map<string, { ascent?: number; descent?: number }>([
    ['arial', { ascent: 1 }],
    ['times new roman', { ascent: 1, descent: 0.204 }],
    ['segoe ui', { ascent: 1.074 }],
]);

/**
 * How far Word raises a superscript and lowers a subscript of a Word document, in pixels, from the ascent and the
 * descent of the face's line (FontCache.getLineMetrics) and, for a face whose script sizes Word takes from its OS/2
 * table, its OS/2 offsets; undefined when the page has no line metrics for the face (the canvas measure stays).
 * Word moves a script by half points: a face sized from its OS/2 table moves it by its OS/2 offset at the font size,
 * at most until its ascent (or descent) meets that of the text, each rounded to half points; any other face (three
 * fifths: Queens Park) moves it that far exactly. Measured in Word 365 (probes apici-corpi and apici-grandi-corpi of
 * the bench, every half point from 6 to 72 pt, and the verifier's v7-apici and v7-apici2, 19 families): Aptos, Book
 * Antiqua, Cambria, Century Gothic, Georgia, Palatino Linotype and Sylfaen 593 lines of 595 as Word, Queens Park 49
 * of 55 and all within half a point (the notes of the Mosaico of Golden Group: 2.5, 3 and 3.5 pt at 8, 9 and 10 pt,
 * where the layout gave 3.84, 4.42 and 4.50); Arial, Times New Roman and Segoe UI align to other metrics
 * (WORD_SCRIPT_ALIGNMENT).
 */
export function getWordScriptOffsets(
    textStyle: Nullable<ITextStyle>,
    fontStyle: IDocumentSkeletonFontStyle,
    policy: IDocumentCompatibilityPolicy,
    lineMetrics: { ascent: number; descent: number; sizeAdjust?: number } | undefined
): { superscript: number; subscript: number } | undefined {
    if (!isTraditionalDocumentCompatibility(policy) || !lineMetrics ||
        (textStyle?.va !== BaselineOffset.SUPERSCRIPT && textStyle?.va !== BaselineOffset.SUBSCRIPT)) {
        return undefined;
    }
    const family = getRunFamily(textStyle);
    const halfPoints = Math.round(fontStyle.originFontSize * 2);
    const scriptHalfPoints = Math.round(fontStyle.fontSize * 2);
    const scale = lineMetrics.sizeAdjust ?? 1;
    const aligned = WORD_SCRIPT_ALIGNMENT.get(family.toLowerCase());
    const ascent = aligned?.ascent ?? lineMetrics.ascent * scale;
    const descent = aligned?.descent ?? lineMetrics.descent * scale;
    let raise = Math.round(ascent * halfPoints) - Math.round(ascent * scriptHalfPoints);
    let drop = Math.round(descent * halfPoints) - Math.round(descent * scriptHalfPoints);
    const offsets = getWordScriptSize(family, fontStyle.originFontSize, policy, textStyle)?.os2
        ? getWordFaceScriptOffsets(family.toLowerCase(), textStyle) ?? WORD_SCRIPT_OS2_OFFSETS.get(family.toLowerCase())
        : undefined;
    if (offsets) {
        raise = Math.min(raise, Math.round(halfPoints * offsets[0] / 2048));
        if (offsets[1] != null && offsets[1] >= 0) {
            drop = Math.min(drop, Math.round(halfPoints * offsets[1] / 2048));
        }
    }
    // half points to pixels, on the grid of Word's PDF (WORD_PDF_UNITS_PER_INCH); an offset of whole half points times
    // 600 over 144 is exact, its halves too
    const onWordGrid = (offset: number) =>
        Math.round(Math.max(0, offset) * WORD_PDF_UNITS_PER_INCH / 144) * 96 / WORD_PDF_UNITS_PER_INCH;
    return { superscript: onWordGrid(raise), subscript: onWordGrid(drop) };
}

export function getDocumentFontStyle(
    textStyle?: Nullable<ITextStyle>,
    fontFamilyFallbacks?: Record<string, string>,
    fontFamilyClasses?: IDocumentStyle['fontFamilyClasses'],
    policy?: IDocumentCompatibilityPolicy
): IDocumentSkeletonFontStyle {
    let wordScriptSizeRatio: number | undefined;
    if ((policy?.mode === 'traditional' || policy?.mode === 'modern') &&
        (textStyle?.va === BaselineOffset.SUPERSCRIPT || textStyle?.va === BaselineOffset.SUBSCRIPT)) {
        wordScriptSizeRatio = getWordScriptSize(getRunFamily(textStyle), textStyle.fs ?? DEFAULT_STYLES.fs, policy, textStyle)?.ratio;
    }
    const scripted = (policy?.mode === 'traditional' || policy?.mode === 'modern') &&
        (textStyle?.va === BaselineOffset.SUPERSCRIPT || textStyle?.va === BaselineOffset.SUBSCRIPT);
    const fontStyle = getFontStyleString(textStyle, fontFamilyFallbacks, fontFamilyClasses, wordScriptSizeRatio, scripted);
    return isTraditionalDocumentCompatibility(policy) ? { ...fontStyle, fontFileMetrics: true } : fontStyle;
}

export function getSmallCapsFontStyle(
    raw: string,
    textStyle: ITextStyle | undefined,
    fontStyle: IDocumentSkeletonFontStyle,
    policy: IDocumentCompatibilityPolicy
): IDocumentSkeletonFontStyle {
    if (!textStyle?.smallCaps || textStyle.caps || raw === raw.toUpperCase()) {
        return fontStyle;
    }
    // Native Office uses synthetic 80% capitals; Word rounds the size to half-points.
    // Keep the authored size for line metrics and kerning-threshold decisions.
    const size = fontStyle.originFontSize * 0.8;
    const fs = policy.mode === 'drawingml' ? size : Math.max(0.5, Math.round(size * 2) / 2);
    return {
        ...getDocumentFontStyle({ ...textStyle, fs }, undefined, undefined, policy),
        originFontSize: fontStyle.originFontSize,
        fontKerning: fontStyle.fontKerning,
    };
}

export function getNominalFontLineHeight(fontSize: number, policy?: IDocumentCompatibilityPolicy): number | undefined {
    // Office renderer compatibility, not an OOXML-specified font metric.
    // Font sizes are points; the layout engine uses 96-DPI pixels.
    return policy?.mode === 'drawingml' && fontSize > 0 ? fontSize * 1.2 * (96 / 72) : undefined;
}

export function isTraditionalDocumentCompatibility(policy?: IDocumentCompatibilityPolicy): boolean {
    return policy?.mode === 'traditional';
}

export function shouldAllowImportedTableMarginOverflow(
    policy: IDocumentCompatibilityPolicy,
    tableSource: ITable | unknown
): boolean {
    if (!policy.table.allowImportedTableMarginOverflow || tableSource == null || typeof tableSource !== 'object') {
        return false;
    }

    const table = tableSource as Partial<ITable>;
    return table.size?.width != null;
}
