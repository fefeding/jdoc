import assert from 'node:assert/strict';
import { mkdir, readFile, writeFile } from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { docxToJson, pdfInfo } from '@fefeding/jdoc';

export const EXAMPLES_DIR = fileURLToPath(new URL('../../examples/', import.meta.url));
export const OUTPUT_DIR = fileURLToPath(new URL('./output/', import.meta.url));

export function readExample(name) {
    return readFile(path.join(EXAMPLES_DIR, name));
}

/** 把转换结果写到 test/node/output/，返回落盘路径 */
export async function saveRaw(fileName, output) {
    await mkdir(OUTPUT_DIR, { recursive: true });
    const target = path.join(OUTPUT_DIR, fileName);
    if (typeof output === 'string') await writeFile(target, output, 'utf8');
    else await writeFile(target, output);
    return target;
}

/** 按「源文件_源格式[_备注]_to_目标格式.扩展名」命名产物 */
export function saveOutput(baseName, output, target, suffix = '') {
    const name = [baseName, suffix].filter(Boolean).join('_');
    return saveRaw(`${name}_to_${target}.${target}`, output);
}

/** HTML 去掉标签与样式后取正文，便于断言转换产物里确实保留了文本 */
export function stripHtml(html) {
    return html
        .replace(/<style\b[^>]*>[\s\S]*?<\/style>/gi, ' ')
        .replace(/<script\b[^>]*>[\s\S]*?<\/script>/gi, ' ')
        .replace(/<[^>]+>/g, ' ')
        .replace(/&nbsp;|&#160;/gi, ' ')
        .replace(/&amp;/gi, '&')
        .replace(/\s+/g, ' ')
        .trim();
}

/** 断言二进制产物的魔数 */
export function assertMagic(bytes, magic, label) {
    assert.ok(bytes instanceof Uint8Array, `${label}: 应为 Uint8Array，实际为 ${typeof bytes}`);
    assert.ok(bytes.length > magic.length, `${label}: 文件过小`);
    assert.equal(Buffer.from(bytes.subarray(0, magic.length)).toString('latin1'), magic, `${label}: 魔数不匹配`);
}

/**
 * 按目标格式校验 convert() 的产物：
 * 二进制格式用魔数 + jdoc 自身的解析器回读，文本格式校验结构与内容保留。
 */
export async function assertConversion(output, target, probe, label = target) {
    if (target === 'md') {
        assert.equal(typeof output, 'string', `${label}: md 应为字符串`);
        assert.ok(output.length > 50, `${label}: md 内容过短`);
        assert.ok(output.includes(probe), `${label}: md 缺少关键文本「${probe}」`);
        return;
    }
    if (target === 'html') {
        assert.equal(typeof output, 'string', `${label}: html 应为字符串`);
        assert.match(output, /^<!DOCTYPE html>/i, `${label}: html 缺少 DOCTYPE`);
        assert.match(output, /<meta charset="utf-8"/i, `${label}: html 缺少 charset 声明`);
        assert.ok(stripHtml(output).includes(probe), `${label}: html 正文缺少关键文本「${probe}」`);
        return;
    }
    if (target === 'docx') {
        assertMagic(output, 'PK\x03\x04', `${label}: docx`);
        const parsed = await docxToJson(output);
        assert.ok(parsed.blocks.length > 0, `${label}: docx 回读后没有内容块`);
        assert.ok(parsed.text?.includes(probe), `${label}: docx 回读后缺少关键文本「${probe}」`);
        return;
    }
    if (target === 'pdf') {
        assertMagic(output, '%PDF-', `${label}: pdf`);
        const info = await pdfInfo(output);
        assert.ok(info.pageCount >= 1, `${label}: pdf 页数应至少为 1`);
        return;
    }
    throw new Error(`未知目标格式：${target}`);
}
