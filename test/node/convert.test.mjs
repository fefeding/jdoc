import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import path from 'node:path';
import { describe, it } from 'node:test';
import { convert, detectFormat, docxToJson, pdfInfo, splitPdf } from '@fefeding/jdoc';
import { assertConversion, assertMagic, OUTPUT_DIR, readExample, saveOutput, saveRaw, stripHtml } from './helpers.mjs';

const ALL_TARGETS = ['md', 'html', 'docx', 'pdf'];

/** examples/ 中体积适中的真实文档：每种源格式各取代表性样例 */
const CASES = [
    { file: '规范.md', from: 'md', probe: '前端编码规范' },
    { file: '规范.html', from: 'html', probe: '前端编码规范' },
    { file: '规范.docx', from: 'docx', probe: '前端编码规范' },
    { file: '规范.pdf', from: 'pdf', probe: '前端编码规范' },
    { file: '商 业 计 划 书.docx', from: 'docx', probe: '商 业 计 划 书' },
    { file: '商 业 计 划 书.html', from: 'html', probe: '商 业 计 划 书' },
    { file: '销售分析表 副本.xlsx', from: 'xlsx', probe: '销售数据' },
    { file: '销售分析表 副本.html', from: 'html', probe: '销售数据' }
];

describe('detectFormat: 真实文档的二进制格式识别', () => {
    for (const [file, expected] of [
        ['规范.docx', 'docx'],
        ['销售分析表 副本.xlsx', 'xlsx'],
        ['企业微信应用介绍.pptx', 'pptx'],
        ['规范.pdf', 'pdf']
    ]) {
        it(`${file} -> ${expected}`, async () => {
            assert.equal(await detectFormat(await readExample(file)), expected);
        });
    }
});

describe('convert: examples 中的真实文档互转', () => {
    for (const { file, from, probe } of CASES) {
        const base = `${path.basename(file, path.extname(file)).replace(/\s+/g, '_')}_${from}`;
        describe(file, () => {
            for (const target of ALL_TARGETS) {
                it(`${from} -> ${target}`, async () => {
                    const input = await readExample(file);
                    const output = await convert(input, target, { from, quality: 'fast' });
                    await assertConversion(output, target, probe, `${file} -> ${target}`);
                    await saveOutput(base, output, target);
                });
            }

            // 不传 from 时，二进制按魔数识别、文本按内容嗅探 html/md
            it(`自动识别源格式 -> md`, async () => {
                const output = await convert(await readExample(file), 'md', { quality: 'fast' });
                assert.equal(typeof output, 'string');
                assert.ok(stripHtml(output).includes(probe), `自动识别后缺少关键文本「${probe}」`);
                await saveOutput(base, output, 'md', 'auto');
            });
        });
    }
});

describe('convert: 表格内容保留', () => {
    it('xlsx -> md/html/docx 保留合并单元格表头', async () => {
        const input = await readExample('销售分析表 副本.xlsx');
        const base = '销售分析表_副本_xlsx';

        const md = await convert(input, 'md', { from: 'xlsx' });
        assert.match(md, /<table>/);
        assert.match(md, /colspan="8"/);
        await saveOutput(base, md, 'md', 'table');

        const html = await convert(input, 'html', { from: 'xlsx' });
        assert.match(html, /<table/);
        assert.ok(stripHtml(html).includes('销售数据'));
        await saveOutput(base, html, 'html', 'table');

        const docx = await convert(input, 'docx', { from: 'xlsx' });
        const { blocks } = await docxToJson(docx);
        assert.ok(blocks.some((block) => block.type === 'table'), 'docx 中应含表格块');
        await saveOutput(base, docx, 'docx', 'table');
    });
});

describe('convert: PPTX 示例', () => {
    const file = '企业微信应用介绍.pptx';
    const probe = '企业微信应用介绍';
    const base = '企业微信应用介绍_pptx';

    for (const target of ['md', 'docx', 'pdf']) {
        it(`pptx -> ${target}`, async () => {
            const output = await convert(await readExample(file), target, { from: 'pptx' });
            await assertConversion(output, target, probe, `${file} -> ${target}`);
            await saveOutput(base, output, target);
        });
    }

    it('pptx -> md 保留幻灯片分隔与图片', async () => {
        const md = await convert(await readExample(file), 'md', { from: 'pptx' });
        assert.match(md, /^# /, '应保留首页标题');
        assert.match(md, /!\[[^\]]*\]\(data:image\//, '应保留幻灯片图片');
    });

    it('pptx -> html', async () => {
        const output = await convert(await readExample(file), 'html', { from: 'pptx' });
        await assertConversion(output, 'html', probe, `${file} -> html`);
        assert.match(output, /<linearGradient/);
        await saveOutput(base, output, 'html');
    });
});

describe('convert: 100MB 扫描版 PDF 示例（按页子集转换）', () => {
    const file = '最新【人教版】9年级数学课本•上册.pdf';
    const base = '最新【人教版】9年级数学课本•上册_pdf';

    it('pdfInfo 可读取大文件页数', async () => {
        const info = await pdfInfo(await readExample(file));
        assert.ok(info.pageCount > 100, `页数异常：${info.pageCount}`);
    });

    it('拆分前两页 -> md/html 保留页面图像', async () => {
        const [part] = await splitPdf(await readExample(file), [[1, 2]]);
        assertMagic(part, '%PDF-', '拆分后的 PDF');
        assert.equal((await pdfInfo(part)).pageCount, 2);
        await saveRaw(`${base}_pages1-2.pdf`, part);

        const md = await convert(part, 'md', { from: 'pdf', quality: 'fast' });
        assert.ok(md.includes('data:image/png;base64,'), '扫描页应转成内嵌图片');
        await saveOutput(base, md, 'md', 'pages1-2');

        const html = await convert(part, 'html', { from: 'pdf', quality: 'fast' });
        assert.match(html, /<img\s/i, '扫描页应转成 <img>');
        await saveOutput(base, html, 'html', 'pages1-2');
    });
});

describe('convert: Node 下的输入形态与落盘', () => {
    it('Buffer / base64 / data URL 三种输入得到同样的结果', async () => {
        const input = await readExample('规范.docx');
        const base = '规范_docx';
        const fromBuffer = await convert(input, 'html', { from: 'docx' });
        const base64 = input.toString('base64');
        const fromBase64 = await convert(base64, 'html', { from: 'docx' });
        const fromDataUrl = await convert(`data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${base64}`, 'html', { from: 'docx' });

        assert.equal(fromBase64, fromBuffer);
        assert.equal(fromDataUrl, fromBuffer);
        await saveOutput(base, fromBuffer, 'html', 'buffer');
        await saveOutput(base, fromBase64, 'html', 'base64');
        await saveOutput(base, fromDataUrl, 'html', 'dataurl');
    });

    it('产物可通过 fs.writeFile 落盘并再次解析', async () => {
        const fileName = '规范_md_fs_write_to_docx.docx';
        const bytes = await convert(await readExample('规范.md'), 'docx', { from: 'md' });
        await saveRaw(fileName, bytes);

        const { text } = await docxToJson(await readFile(path.join(OUTPUT_DIR, fileName)));
        assert.ok(text.includes('前端编码规范'));
    });
});
