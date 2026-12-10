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

export const DOCS_LAYOUT_WORKER_PLUGIN_CONFIG_KEY = 'docs-layout-worker.config';

export const configSymbol = Symbol(DOCS_LAYOUT_WORKER_PLUGIN_CONFIG_KEY);

export const DEFAULT_DOCS_LAYOUT_WORKER_REQUEST_TIMEOUT_MS = 15_000;

export interface IDocsLayoutFontFace {
    family: string;
    /** Font bytes or a CSS FontFace source, such as url("https://example.test/font.woff2"). */
    source: string | ArrayBuffer;
    descriptors?: FontFaceDescriptors;
}

/**
 * The fonts of a host that measures text with its own data (FontCache resolvers, font faces it adds at run time), as
 * the layout Worker must measure it too: the client sends what `capture` returns with a session and with every layout
 * start after `revision` changed, and the Worker gives it to the `apply` of its IDocsLayoutWorkerHostFonts before it
 * lays out. The state is the host's own: Univer only carries it.
 */
export interface IDocsLayoutHostFontSource {
    /** A number that changes whenever what `capture` would return changes. */
    revision(): number;
    /**
     * The structured-cloneable state of the fonts now, for one Worker: `runtimeEpoch` changes when a new Worker is
     * started, so that a host sending only what a Worker has not received yet starts again for it.
     */
    capture(runtimeEpoch: number): unknown;
}

export interface IUniverDocsLayoutWorkerConfig {
    workerFactory?: () => Worker;
    /** Licensed web fonts to load in both the rendering context and the layout Worker before layout. */
    fontFaces?: IDocsLayoutFontFace[];
    /** The fonts of the host, measured in the Worker as in the rendering context (IDocsLayoutHostFontSource). */
    hostFonts?: IDocsLayoutHostFontSource;
    /** Maximum time allowed for one Worker RPC request before recovery starts. */
    requestTimeoutMs?: number;
}

export const defaultPluginDocsLayoutWorkerConfig: IUniverDocsLayoutWorkerConfig = {
    requestTimeoutMs: DEFAULT_DOCS_LAYOUT_WORKER_REQUEST_TIMEOUT_MS,
};
