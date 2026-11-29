/**
 * 文档互转统一门面
 *
 * 以「文档块模型（DocxBlock）」为中间表示，提供任意格式间的转换：
 *
 *   md / docx / xlsx / pptx / html / pdf  ->  blocks  ->  md / docx / html / pdf
 *
 * 各格式分别提供细粒度函数（如 `markdownToBlocks` / `blocksToPdf`），
 * `convert()` 则是「自动识别源格式 -> 转成目标格式」的一站式入口。
 *
 * @module convert
 */

import { toUint8Array, detectFormat, type DocInput } from '../core/input';
import type { DocFormat } from '../core/errors';
import { docxToJson, jsonToDocx, blocksToHtml } from '../docx/index';
import { markdownToBlocks, blocksToMarkdown } from './markdown';
import { htmlToBlocks } from './html';
import { pdfToBlocks } from './pdf';
import { blocksToPdf } from './blocks-to-pdf';
import { xlsxToBlocks } from './xlsx';
import { pptxToBlocks } from './pptx';
import { pptxToPdf } from './pptx-pdf';
import { pptxToSlideHtml } from './pptx-html';
import type { DocxBlock, DocxDocument } from '../docx/types';
import type { DocAsset } from '../core/asset';
import type { PdfFontSet } from '../pdf/types';

export { markdownToBlocks, blocksToMarkdown } from './markdown';
export { htmlToBlocks } from './html';
export { pdfToBlocks } from './pdf';
export { blocksToPdf } from './blocks-to-pdf';
export { xlsxToBlocks } from './xlsx';
export { pptxToBlocks } from './pptx';
export { pptxToPdf } from './pptx-pdf';
export { pptxToSlideHtml } from './pptx-html';
export type { MarkdownToBlocksOptions, BlocksToMarkdownOptions } from './markdown';
export type { PdfToBlocksOptions, PdfToBlocksResult } from './pdf';
export type { BlocksToPdfOptions } from './blocks-to-pdf';
export type { XlsxToBlocksOptions, XlsxToBlocksResult } from './xlsx';
export type { PptxToBlocksOptions, PptxToBlocksResult } from './pptx';

/** 可转换的目标格式 */
export type ConvertTarget = 'docx' | 'pdf' | 'md' | 'html';

/** 转换阶段 */
export type ConvertStage = 'parse' | 'layout' | 'save' | 'done';

/** 转换进度（慢文档给宿主/UI 展示用；回调均在宿主事件循环内同步触发） */
export interface ConvertProgress {
    stage: ConvertStage;
    /** 面向用户的阶段说明，如「正在排版表格…」 */
    message: string;
    /** 粗略百分比 0-100；不确定时省略 */
    percent?: number;
}

/** convert 选项 */
export interface ConvertOptions {
    /** 源格式（缺省自动识别；文本类 Html 需显式指定 'html'） */
    from?: DocFormat | 'html';
    /** 内嵌字体（生成 PDF 且含中文时必须） */
    fonts?: PdfFontSet;
    /** 是否自动探测系统字体（仅 Node 端），默认 true */
    autoFont?: boolean;
    /** PDF 解析质量：'fast' | 'layout'，默认 'layout' */
    quality?: 'fast' | 'layout';
    /** 资源表，用于还原图片 assetId */
    assets?: DocAsset[] | Record<string, DocAsset> | { assets?: DocAsset[] };
    /** 输出标题（HTML 的 <title>、文档属性），缺省用源文档标题或文件名 */
    title?: string;
    /**
     * pdfjs worker 地址（Node 端）。当 pdfjs 被打包器内联进 bundle（VS Code 扩展、
     * Electron 应用等）时，它内置的相对 worker 路径会失效，PDF 解析会直接失败，
     * 需显式给出 worker 文件的地址。
     */
    workerSrc?: string;
    /** cMap / 标准字体 / wasm 资源目录与内嵌资源 worker（Node 端，透传给 PDF 解析） */
    cMapUrl?: string;
    standardFontDataUrl?: string;
    wasmUrl?: string;
    embeddedWorkerPath?: string;
    /** 进度回调：解析/排版/保存各阶段至少回调一次，PDF 排版按元素逐条回调 */
    onProgress?: (progress: ConvertProgress) => void;
    /** 取消信号：在阶段边界与 PDF 逐元素/逐行排版处检查，取消后抛 AbortError */
    signal?: AbortSignal;
}

/** 把字节解码为 UTF-8 文本 */
function decodeText(bytes: Uint8Array): string {
    if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) bytes = bytes.subarray(3);
    return new TextDecoder('utf-8', { fatal: false }).decode(bytes);
}

/** 粗略判断文本是否像 HTML */
function looksLikeHtml(text: string): boolean {
    return /^\s*<(!doctype\s+html|html|head|body|div|p|table|section|article)\b/i.test(text);
}

/** 把 HTML 片段包成可直接在浏览器 / IDE 预览打开的完整文档 */
function wrapStandaloneHtml(fragment: string, title?: string): string {
    // 片段本身只带 .docx-body（深色文字）不带页面背景，暗色主题的预览器里会变成
    // 深色文字落在暗背景上几乎不可见；这里显式声明 charset 与页面底色。
    const safeTitle = (title || 'Document')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
    // 纸张之外留中性底色、页面居中；打印时去掉阴影与底色。
    // 缩放一律交给 CSS：纸张 max-width:100% 自适应，窄屏不出现横向滚动条，
    // 不往文档里注入任何脚本 / 工具条（转换产物应保持纯内容）。
    const shellStyle = `html,body{margin:0;padding:0;background:#eef0f3}
body{padding:24px 12px}
/* body > 提高优先级：片段自带样式表在其后输出，同名的 .docx-page 规则会赢 */
body > .docx-page{margin:0 auto;max-width:100%}
@media print{html,body{background:#fff;padding:0}body > .docx-page{margin:0;box-shadow:none;width:auto!important;min-height:auto;padding:0}}`;
    return [
        '<!DOCTYPE html>',
        '<html lang="zh">',
        '<head>',
        '<meta charset="utf-8"/>',
        '<meta name="viewport" content="width=device-width, initial-scale=1"/>',
        `<title>${safeTitle}</title>`,
        `<style>${shellStyle}</style>`,
        '</head>',
        '<body>',
        fragment,
        '</body>',
        '</html>'
    ].join('\n');
}

/**
 * 格式互转：源格式 -> 文档块模型 -> 目标格式
 *
 * @param input - 源文件字节 / data URL / base64 / Blob
 * @param target - 目标格式
 * @param options - 源格式指定、字体、资源表等
 * @returns 二进制目标（docx / pdf）返回 Uint8Array；文本目标（md / html）返回字符串
 *
 * @example
 * ```js
 * const pdf = await convert(docxBytes, 'pdf');            // docx -> pdf
 * const md  = await convert(pdfBytes, 'md');              // pdf -> markdown
 * const html = await convert(markdownBytes, 'html');       // markdown -> html
 * ```
 */
export async function convert(
    input: DocInput,
    target: ConvertTarget,
    options: ConvertOptions = {}
): Promise<Uint8Array | string> {
    let from = options.from as string | undefined;
    // 字符串输入：文本类格式（md/html/txt）按原始文本处理；二进制格式（docx/pdf）
    // 按 base64 / data URL 处理（与 DocInput 约定一致）。data: 前缀一律走 base64。
    let bytes: Uint8Array;
    const textish = from === 'md' || from === 'html' || from === 'txt' || from === undefined;
    if (typeof input === 'string' && !input.startsWith('data:') && textish) {
        bytes = new TextEncoder().encode(input);
    } else {
        bytes = await toUint8Array(input);
    }

    if (!from) {
        const detected = await detectFormat(bytes);
        if (detected) from = detected;
        else {
            // 文本类：按内容嗅探 html，否则当作 markdown
            const text = decodeText(bytes);
            from = looksLikeHtml(text) ? 'html' : 'md';
        }
    }

    const report = (stage: ConvertStage, message: string, percent?: number) => {
        options.signal?.throwIfAborted();
        options.onProgress?.({ stage, message, percent });
    };
    const finish = <T>(value: T): T => {
        report('done', '转换完成', 100);
        return value;
    };
    report('parse', `正在解析 ${from} 文档…`, 5);

    // ---- 源 -> blocks ----
    // PPTX -> PDF / HTML 例外：幻灯片是「固定画布 + 绝对定位元素」，走幻灯片版式直排
    // （每页 = 一张幻灯片）。经 blocks 中转的流式排版会把 16:9 幻灯片重排成 A4
    // 竖版：绝对定位的文本框互相叠压、大图溢出成多页、页尾大面积留白。
    if (from === 'pptx' && target === 'pdf') {
        return finish(await pptxToPdf(bytes, { fonts: options.fonts, autoFont: options.autoFont }));
    }
    if (from === 'pptx' && target === 'html') {
        return finish(await pptxToSlideHtml(bytes, { title: options.title }));
    }

    let blocks: DocxBlock[] = [];
    let metadata: DocxDocument['metadata'];
    let assets: DocAsset[] | undefined;
    let section: DocxDocument['section'];

    if (from === 'docx') {
        const result = await docxToJson(bytes, { assets: 'extract' });
        blocks = result.blocks;
        metadata = result.metadata;
        assets = result.assets;
        section = result.section;
    } else if (from === 'xlsx') {
        const result = await xlsxToBlocks(bytes);
        blocks = result.blocks;
        metadata = result.metadata;
        assets = result.assets;
    } else if (from === 'pptx') {
        // md 目标需要页分隔（Markdown 没有「页」的概念）；其余目标各有分页机制，不要插分隔线
        const result = await pptxToBlocks(bytes, { slideSeparator: target === 'md' });
        blocks = result.blocks;
        metadata = result.metadata;
        assets = result.assets;
    } else if (from === 'md') {
        blocks = markdownToBlocks(bytes);
    } else if (from === 'html') {
        blocks = htmlToBlocks(decodeText(bytes));
    } else if (from === 'pdf') {
        const result = await pdfToBlocks(bytes, {
            quality: options.quality,
            workerSrc: options.workerSrc,
            cMapUrl: options.cMapUrl,
            standardFontDataUrl: options.standardFontDataUrl,
            wasmUrl: options.wasmUrl,
            embeddedWorkerPath: options.embeddedWorkerPath
        });
        blocks = result.blocks;
        metadata = result.metadata as DocxDocument['metadata'];
        // 页面图像：图片块只存 assetId，字节在这张表里，缺了 md / html 会整篇丢图
        assets = result.assets;
    } else {
        // txt 或其它：当作纯文本 markdown
        blocks = markdownToBlocks(decodeText(bytes));
    }

    // 图表块只在 HTML 目标渲染成矢量 SVG；md / docx / pdf 没有矢量绘图能力，
    // 退化成随块携带的数据表（图表数据不丢，只是换了呈现形式）。
    if (target !== 'html' && blocks.some((block) => block.type === 'chart')) {
        blocks = blocks.flatMap((block) => (block.type === 'chart' ? (block.fallback ? [block.fallback] : []) : [block]));
    }

    // ---- blocks -> 目标 ----
    report('layout', `正在生成 ${target.toUpperCase()} 文档…`, 30);
    const pool = mergeAssets(options.assets, assets);
    if (target === 'docx') {
        return finish(
            jsonToDocx({ metadata, blocks, assets: Array.isArray(pool) ? pool : (pool ? Object.values(pool) : undefined) })
        );
    }
    if (target === 'pdf') {
        return finish(
            await blocksToPdf(
                { metadata, blocks },
                { assets: pool, fonts: options.fonts, autoFont: options.autoFont, onProgress: options.onProgress, signal: options.signal }
            )
        );
    }
    if (target === 'md') {
        // PPTX 的图片宽高是幻灯片画布坐标，写进 md 的 title 只是噪音；
        // 其它来源的宽高是显示尺寸，保留（md -> blocks -> md 往返要还原）
        return finish(blocksToMarkdown({ blocks }, { assets: pool, imageSizes: from !== 'pptx' }));
    }
    if (target === 'html') {
        // assets 必须带上：图片块只存 assetId，缺资源表会解析不出 data URL 而整块丢弃
        // （表现就是「转出来的 HTML 一张图都没有」）。section 同理，缺了就退回 A4 兜底纸张。
        const fragment = blocksToHtml(
            { metadata, blocks, section, assets: Array.isArray(pool) ? pool : (pool ? Object.values(pool) : undefined) },
            { includeStyle: true }
        );
        return finish(wrapStandaloneHtml(fragment, (metadata as { title?: string } | undefined)?.title));
    }
    throw new TypeError(`不支持的目标格式：${target}`);
}

/** 合并调用方传入的资源表与解析得到的资源表（统一为数组形态） */
function mergeAssets(
    fromOptions: ConvertOptions['assets'],
    fromParse: DocAsset[] | undefined
): DocAsset[] | undefined {
    const list: DocAsset[] = [];
    if (fromOptions) {
        if (Array.isArray(fromOptions)) list.push(...fromOptions);
        else if ('assets' in fromOptions && fromOptions.assets) list.push(...(fromOptions.assets as DocAsset[] | undefined || []));
        else list.push(...Object.values(fromOptions));
    }
    if (fromParse) list.push(...fromParse);
    return list.length ? list : undefined;
}
