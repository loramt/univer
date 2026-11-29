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
import { BooleanNumber, DocumentFlavor, resolveDocumentParagraphStyle } from '@univerjs/core';
import { describe, expect, it } from 'vitest';
import { createDocumentLineBreaker } from '../document-line-breaker';

function segments(document: IDocumentData, text: string): string[] {
    const paragraph = document.body?.paragraphs?.[0];
    const style = resolveDocumentParagraphStyle(document.documentStyle, paragraph?.paragraphStyle, {
        styles: document.styles,
        paragraphStyleId: paragraph?.styleId,
    });
    const breaker = createDocumentLineBreaker(document, style, text, 0);
    const result: string[] = [];
    let start = 0;
    let point = breaker.nextBreakPoint();
    while (point) {
        result.push(text.slice(start, point.position));
        start = point.position;
        point = breaker.nextBreakPoint();
    }
    return result;
}

describe('document word wrapping', () => {
    it('keeps words joined by a slash whole in Word documents', () => {
        const word: IDocumentData = { id: 'doc', documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL } };
        // Word never ends a line at a slash between letters: "6/A" and "titolarità/rappresentanza" move whole.
        expect(segments(word, 'allegato 6/A e titolarità/rappresentanza')).toEqual(['allegato ', '6/A ', 'e ', 'titolarità/rappresentanza']);
        expect(segments(word, 'teleriscaldamento/ teleraffrescamento')).toEqual(['teleriscaldamento/ ', 'teleraffrescamento']);
        // Nor at slashes between letters ("input//output", the verifier's probe v9-barra), while the slashes of a
        // scheme keep the break that marks the start of a link.
        expect(segments(word, 'input//output e a/b/c/d')).toEqual(['input//output ', 'e ', 'a/b/c/d']);
        expect(segments(word, 'https://example.com')).toEqual(['https://', 'example.com']);
        const modern: IDocumentData = { id: 'doc', documentStyle: { documentFlavor: DocumentFlavor.MODERN } };
        expect(segments(modern, 'titolarità/rappresentanza')).toEqual(['titolarità/', 'rappresentanza']);
        expect(segments(modern, 'input//output')).toEqual(['input//', 'output']);
    });

    it('breaks at every space in Word documents', () => {
        const word: IDocumentData = { id: 'doc', documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL } };
        // Word breaks before a slash, a closing bracket or a punctuation mark that follows a space, and after an
        // opening bracket and a space, where Unicode keeps them with the word before or after: "personale / consulenza"
        // (the verifier's probe v9-barra) and the probe larghezze.
        expect(segments(word, 'personale / consulenza')).toEqual(['personale ', '/ ', 'consulenza']);
        expect(segments(word, '999 ... ,,, ;;; ::: ((( )))')).toEqual(['999 ', '... ', ',,, ', ';;; ', '::: ', '((( ', ')))']);
        // Without a space the punctuation stays with its word.
        expect(segments(word, 'parola, (altra) e/o fine.')).toEqual(['parola, ', '(altra) ', 'e/o ', 'fine.']);
        const modern: IDocumentData = { id: 'doc', documentStyle: { documentFlavor: DocumentFlavor.MODERN } };
        expect(segments(modern, 'personale / consulenza')).toEqual(['personale / ', 'consulenza']);
        expect(segments(modern, '999 ... ((( )))')).toEqual(['999 ... ', '((( )))']);
    });

    it('keeps a no-break space with the word before it also after a space in Word documents', () => {
        const word: IDocumentData = { id: 'doc', documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL } };
        // Word takes "il" to the next line with "\u00A025,6%" (Mosaico of Golden Group, page 11): no line begins with
        // the no-break space.
        expect(segments(word, 'e il \u00A025,6%\u00A0delle')).toEqual(['e ', 'il \u00A025,6%\u00A0delle']);
        const modern: IDocumentData = { id: 'doc', documentStyle: { documentFlavor: DocumentFlavor.MODERN } };
        expect(segments(modern, 'e il \u00A025,6%\u00A0delle')).toEqual(['e ', 'il ', '\u00A025,6%\u00A0delle']);
    });

    it('breaks between two en dashes in Word documents, and keeps a series of hyphens whole', () => {
        const word: IDocumentData = { id: 'doc', documentStyle: { documentFlavor: DocumentFlavor.TRADITIONAL } };
        // Word ends a line after the first two en dashes of "––––––" (the probe larghezze).
        expect(segments(word, 'a ------ \u2013\u2013\u2013\u2013 b')).toEqual(['a ', '------ ', '\u2013', '\u2013', '\u2013', '\u2013 ', 'b']);
        const modern: IDocumentData = { id: 'doc', documentStyle: { documentFlavor: DocumentFlavor.MODERN } };
        expect(segments(modern, 'a ------ \u2013\u2013\u2013\u2013 b')).toEqual(['a ', '------ ', '\u2013\u2013\u2013\u2013 ', 'b']);
    });

    it('breaks after a dash but not before one that follows a word, as Word does', () => {
        const document: IDocumentData = { id: 'doc', documentStyle: { documentFlavor: DocumentFlavor.MODERN } };
        // Word measured with every dash at the margin: em dash, en dash and hyphen behave the same.
        for (const dash of ['\u2014', '\u2013', '-']) {
            expect(segments(document, `office${dash}fly`)).toEqual([`office${dash}`, 'fly']);
            expect(segments(document, `office ${dash}fly`)).toEqual(['office ', `${dash}`, 'fly']);
            expect(segments(document, `office${dash} fly`)).toEqual([`office${dash} `, 'fly']);
            expect(segments(document, `office ${dash} fly`)).toEqual(['office ', `${dash} `, 'fly']);
        }
        // Two em dashes stay together.
        expect(segments(document, 'a\u2014\u2014b')).toEqual(['a\u2014\u2014', 'b']);
    });

    it('uses authored Korean language for spreadsheet shapes while preserving Latin words in Korean runs', () => {
        const document: IDocumentData = {
            id: 'shape',
            documentStyle: { documentFlavor: DocumentFlavor.UNSPECIFIED, defaultParagraphStyle: { wordWrap: BooleanNumber.FALSE } },
            body: { dataStream: '오늘 전략을 abcdef', textRuns: [{ st: 0, ed: 13, ts: { lang: 'ko-KR' } }] },
        };
        expect(segments(document, document.body!.dataStream)).toEqual(['오늘 ', '전략을 ', 'abcdef']);
        document.documentStyle.defaultParagraphStyle!.wordWrap = BooleanNumber.TRUE;
        expect(segments(document, document.body!.dataStream)).toEqual(['오', '늘 ', '전', '략', '을 ', 'abcdef']);
        document.body!.textRuns = [];
        document.documentStyle.defaultParagraphStyle!.wordWrap = BooleanNumber.FALSE;
        expect(segments(document, document.body!.dataStream)).toEqual(['오', '늘 ', '전', '략', '을 ', 'abcdef']);
    });

    it('recognizes Korean in Word documents with English document defaults', () => {
        const document: IDocumentData = {
            id: 'doc',
            documentStyle: { documentFlavor: DocumentFlavor.MODERN, textStyle: { lang: 'en-US' } },
        };
        expect(segments(document, '오늘 전략을')).toEqual(['오늘 ', '전략을']);
    });

    it('keeps adjacent Latin and Hangul in one word without joining Chinese characters', () => {
        const document: IDocumentData = {
            id: 'mixed',
            documentStyle: { documentFlavor: DocumentFlavor.MODERN },
        };
        expect(segments(document, 'abc한글xyz 中文')).toEqual(['abc한글xyz ', '中', '文']);
    });

    it('does not require a persisted default to keep authored Korean shape text together', () => {
        const document: IDocumentData = {
            id: 'shape',
            documentStyle: { documentFlavor: DocumentFlavor.UNSPECIFIED, textStyle: { lang: 'ko-KR' } },
        };
        expect(segments(document, '오늘 전략을')).toEqual(['오늘 ', '전략을']);
        expect(document.documentStyle.defaultParagraphStyle).toBeUndefined();
    });

    it('resolves language from the matching run when shaping a later paragraph', () => {
        const text = 'before\r오늘 전략을';
        const document: IDocumentData = {
            id: 'shape',
            documentStyle: { documentFlavor: DocumentFlavor.UNSPECIFIED, defaultParagraphStyle: { wordWrap: BooleanNumber.FALSE } },
            body: { dataStream: text, textRuns: [{ st: 0, ed: 7, ts: { lang: 'en-US' } }, { st: 7, ed: text.length, ts: { lang: 'ko-KR' } }] },
        };
        const breaker = createDocumentLineBreaker(document, {}, text.slice(7), 7);
        expect(breaker.nextBreakPoint()?.position).toBe(3);
        expect(breaker.nextBreakPoint()?.position).toBe(6);
        expect(breaker.nextBreakPoint()).toBeNull();
    });

    it('keeps grapheme clusters intact and resolves language changes in mixed text', () => {
        const text = 'ab e\u0301f 오늘 전략을';
        const document: IDocumentData = {
            id: 'doc',
            documentStyle: { documentFlavor: DocumentFlavor.MODERN, defaultParagraphStyle: { wordWrap: BooleanNumber.TRUE } },
            body: { dataStream: text, textRuns: [{ st: 0, ed: 7, ts: { lang: 'en-US' } }, { st: 7, ed: text.length, ts: { lang: 'ko-KR' } }] },
        };
        expect(segments(document, text)).toEqual(['a', 'b ', 'e\u0301', 'f ', '오', '늘 ', '전', '략', '을']);
    });
});
