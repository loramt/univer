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

import type { Nullable } from '@univerjs/core';
import { BooleanNumber } from '@univerjs/core';
import type { ILineBreakRule } from './rule';
import { Break, BreakPointType } from './break';
import { AI, AL, B2, BA, BK, CB, CJ, CR, GL, H2, H3, HL, HY, ID, JL, JT, JV, LF, NL, NS, OP, QU, RI, SA, SG, SP, SY, WJ, XX, ZW, ZWJ } from './classes';
import { CI_BRK, CP_BRK, DI_BRK, IN_BRK, pairTable, PR_BRK } from './pairs';
import { Rule } from './rule';
import data from './trie-data';
import UnicodeTrie from './unicode-trie';

interface ILineBreakExtension {
    (breaker: LineBreaker): void;
}

const classTrie = new UnicodeTrie(data);

function mapClass(c: number) {
    switch (c) {
        case AI:
            return AL;

        case SA:
        case SG:
        case XX:
            return AL;

        case CJ:
            return NS;

        default:
            return c;
    }
}

function mapFirst(c: number) {
    switch (c) {
        case LF:
        case NL:
            return BK;

        case SP:
            return WJ;

        default:
            return c;
    }
}

export interface IBreakPoints {
    readonly content: string;
    nextBreakPoint(): Nullable<Break>;
}

export class LineBreaker implements IBreakPoints {
    protected _pos: number = 0;
    private _lastPos: number = 0;
    private _curClass: Nullable<number> = null;
    protected _codePoint: Nullable<number> = null;
    protected _lastCodePoint: Nullable<number> = null;
    private _nextClass: Nullable<number> = null;
    private _lb8a: boolean = false;
    private _lb21a: boolean = false;
    private _lb30a: number = 0;
    private _rule: Rule = new Rule();

    constructor(public content: string) {}

    use(extension: ILineBreakExtension) {
        extension(this);

        return this;
    }

    addRule(key: string, rule: ILineBreakRule) {
        this._rule.add(key, rule);

        return this;
    }

    nextBreakPoint() {
        // get the first char if we're at the beginning of the string
        if (this._curClass == null) {
            const firstClass = this._nextCharClass();
            this._curClass = mapFirst(firstClass);
            this._nextClass = firstClass;
            this._lb8a = firstClass === ZWJ;
            this._lb30a = 0;
        }

        while (this._pos < this.content.length) {
            this._lastPos = this._pos;
            const lastClass = this._nextClass;
            this._nextClass = this._nextCharClass();

            // explicit newline
            if (this._curClass === BK || (this._curClass === CR && this._nextClass !== LF)) {
                this._curClass = mapFirst(mapClass(this._nextClass));
                return new Break(this._lastPos, BreakPointType.Mandatory);
            }

            if (this._rule.shouldBreak(this._codePoint!, this._lastCodePoint, this._nextClass)) {
                this._curClass = mapFirst(mapClass(this._nextClass));
                return new Break(this._lastPos);
            }

            let shouldBreak = this._getSimpleBreak();

            if (shouldBreak === null) {
                shouldBreak = this._getPairTableBreak(lastClass!);
            }

            // Rule LB8a
            this._lb8a = this._nextClass === ZWJ;

            if (shouldBreak) {
                return new Break(this._lastPos);
            }
        }

        if (this._lastPos < this.content.length) {
            this._lastPos = this.content.length;
            return new Break(this.content.length);
        }

        return null;
    }

    protected _getNextCodePoint() {
        const code = this.content.charCodeAt(this._pos++);
        const next = this.content.charCodeAt(this._pos);

        // If a surrogate pair
        if (code >= 0xD800 && code <= 0xDBFF && next >= 0xDC00 && next <= 0xDFFF) {
            this._pos++;
            return (code - 0xD800) * 0x400 + (next - 0xDC00) + 0x10000;
        }

        return code;
    }

    protected _nextCharClass() {
        const nextCodePoint = this._getNextCodePoint();
        this._lastCodePoint = this._codePoint;
        this._codePoint = nextCodePoint;
        return mapClass(classTrie.get(nextCodePoint));
    }

    private _getSimpleBreak() {
        // handle classes not handled by the pair table
        switch (this._nextClass) {
            case SP:
                return false;

            case BK:
            case LF:
            case NL:
                this._curClass = BK;
                return false;

            case CR:
                this._curClass = CR;
                return false;
        }

        return null;
    }

    /** The kind of break between two classes: the pair table of UAX #14. */
    protected _pairBreak(curClass: number, nextClass: number): number {
        return pairTable[curClass][nextClass];
    }

    private _getPairTableBreak(lastClass: number) {
        // if not handled already, use the pair table
        let shouldBreak = false;

        switch (this._pairBreak(this._curClass!, this._nextClass!)) {
            case DI_BRK: // Direct break
                shouldBreak = true;
                break;

            case IN_BRK: // possible indirect break
                shouldBreak = lastClass === SP;
                break;

            case CI_BRK:
                shouldBreak = lastClass === SP;
                if (!shouldBreak) {
                    shouldBreak = false;
                    return shouldBreak;
                }
                break;

            case CP_BRK: // prohibited for combining marks
                if (lastClass !== SP) {
                    return shouldBreak;
                }
                break;

            case PR_BRK:
                break;
        }

        if (this._lb8a) {
            shouldBreak = false;
        }

        // Rule LB21a
        if (this._lb21a && (this._curClass === HY || this._curClass === BA)) {
            shouldBreak = false;
            this._lb21a = false;
        } else {
            this._lb21a = this._curClass === HL;
        }

        // Rule LB30a
        if (this._curClass === RI) {
            this._lb30a++;
            if (this._lb30a === 2 && this._nextClass === RI) {
                shouldBreak = true;
                this._lb30a = 0;
            }
        } else {
            this._lb30a = 0;
        }

        this._curClass = this._nextClass;

        return shouldBreak;
    }
}

/**
 * Line breaks of documents, as Word makes them. UAX #14 allows a break before an em dash (B2) as well as after it;
 * Word breaks after an em dash but never before one that follows a letter or a number, as it does for the en dash
 * and the hyphen (BA, HY): "office—fly" ends a line as "office—", never as "office" with "—fly" below. After a
 * space the break before the dash stays, as for the other dashes.
 */
/**
 * The character a note reference stands on in a document (U+FFFC, the only character of class CB) sticks to the text
 * around it as a letter does: Word keeps 'FAQ³' and 'd’imposta.³' whole at the end of a line (Mosaico of Golden
 * Group, page 53), where UAX #14 breaks before a contingent break.
 */
function noteReferenceClass(charClass: number, codePoint: Nullable<number>): number {
    return charClass === CB && codePoint === 0xFFFC ? AL : charClass;
}

const SOLIDUS = 0x2F;
const NO_BREAK_SPACE = 0xA0;
const EN_DASH = 0x2013;

export class WordLineBreaker extends LineBreaker {
    /** The character before the last one read. */
    protected _codePointBeforeLast: Nullable<number> = null;
    /** The character before the slashes the last one read follows: whether they join two words. */
    protected _codePointBeforeSlashes: Nullable<number> = null;

    /**
     * @param content The text to break.
     * @param _wordBreaks Word documents, which break lines as Word does where Unicode does not:
     * - every space gives a break, also before a slash, a closing bracket or a punctuation mark and after an opening
     *   bracket, which Unicode keeps with the word before or after across spaces (LB13, LB14, LB16, LB17). Word breaks
     *   "personale / consulenza" before the slash when "personale /" does not fit (the verifier's probe v9-barra, B9
     *   of the ninth check), and "999999 ...... ,,,,,, ;;;;;; :::::: (((((( ))))))" at every space (the probe
     *   larghezze); no line of the 176 PDFs of Word of the bench ends where Unicode would break across a space and
     *   Word does not;
     * - no break after a slash, or slashes, between a letter or a digit and a letter: Word keeps "6/A",
     *   "titolarità/rappresentanza" and "input//output" whole. In 176 of its PDFs of the bench no line ends at a slash
     *   followed by anything but a space or the end of the paragraph, while Unicode allows the break there. The
     *   slashes of a scheme ("https://") keep their break, which marks the start of a link (the link enhancer, which
     *   breaks links at their hyphens);
     * - no break before a no-break space, also after a space: Word keeps "il \u00A025,6%" whole and takes "il" to the
     *   next line (Mosaico of Golden Group, page 11), where Unicode breaks after the space (LB18) and the line began
     *   with the no-break space;
     * - a break between two en dashes: Word ends a line inside a series of them, after the first two of "––––––"
     *   (the probe larghezze, TR of the fifteenth check), where Unicode keeps them together (LB21). A series of
     *   hyphens stays whole, as in Word.
     */
    constructor(content: string, private readonly _wordBreaks = false) {
        super(content);
    }

    protected override _nextCharClass() {
        this._codePointBeforeLast = this._lastCodePoint;
        const charClass = noteReferenceClass(super._nextCharClass(), this._codePoint);
        this._trackSlashes();
        return charClass;
    }

    /** Records the character before the slashes that the character just read begins. */
    protected _trackSlashes() {
        if (this._codePoint === SOLIDUS && this._lastCodePoint !== SOLIDUS) {
            this._codePointBeforeSlashes = this._lastCodePoint;
        }
    }

    protected override _pairBreak(curClass: number, nextClass: number): number {
        if (this._wordBreaks && curClass === SY && (nextClass === AL || nextClass === HL) && this._lastCodePoint === SOLIDUS &&
            this._codePointBeforeSlashes != null && /[\p{L}\p{N}]/u.test(String.fromCodePoint(this._codePointBeforeSlashes))) {
            return IN_BRK;
        }
        if (this._wordBreaks && nextClass === GL && this._codePoint === NO_BREAK_SPACE) {
            return PR_BRK;
        }
        if (this._wordBreaks && curClass === BA && nextClass === BA && this._lastCodePoint === EN_DASH && this._codePoint === EN_DASH) {
            return DI_BRK;
        }
        const pair = pairTable[curClass][nextClass];
        if (nextClass === B2 && pair === DI_BRK && pairTable[curClass][BA] === IN_BRK) {
            return IN_BRK;
        }
        // A quotation mark, a space and an opening bracket break at the space, as in Word and as Unicode 15.1 left
        // the old rule LB15 behind: in Word 365 'regime “de minimis” (Regolamento' goes to the next line before the
        // bracket, not before the quoted word.
        if (curClass === QU && nextClass === OP) {
            return IN_BRK;
        }
        // Word breaks at every space: what Unicode forbids across spaces becomes a break at the space. A zero width space
        // and a word joiner keep their own rules, which are about the character and not about the space before it.
        if (this._wordBreaks && pair === PR_BRK && nextClass !== ZW && nextClass !== WJ) {
            return IN_BRK;
        }
        return pair;
    }
}

export class DocumentLineBreaker extends WordLineBreaker {
    constructor(
        content: string,
        private readonly _wordWrap: BooleanNumber,
        private readonly _languageAt?: (offset: number) => string | undefined,
        private readonly _inferKorean = true,
        wordBreaks = false
    ) {
        super(content, wordBreaks);
    }

    protected override _nextCharClass() {
        const offset = this._pos;
        const nextCodePoint = this._getNextCodePoint();
        const rawClass = classTrie.get(nextCodePoint);
        this._codePointBeforeLast = this._lastCodePoint;
        this._lastCodePoint = this._codePoint;
        this._codePoint = nextCodePoint;
        this._trackSlashes();

        if (this._wordWrap === BooleanNumber.FALSE) {
            if ((rawClass === H2 || rawClass === H3 || rawClass === JL || rawClass === JV || rawClass === JT)
                && (this._inferKorean || /^ko(?:-|$)/i.test(this._languageAt?.(offset) ?? ''))) {
                return AL;
            }
        } else if (rawClass === AL && /\p{Script=Latin}/u.test(String.fromCodePoint(nextCodePoint))
            && !/^ko(?:-|$)/i.test(this._languageAt?.(offset) ?? '')) {
            return ID;
        }
        return noteReferenceClass(mapClass(rawClass), nextCodePoint);
    }
}
