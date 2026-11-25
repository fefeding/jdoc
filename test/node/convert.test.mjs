import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { describe, it } from 'node:test';
import { convert, detectFormat, docxToJson, pdfInfo, splitPdf } from '@fefeding/jdoc';
import { assertConversion, assertMagic, readExample, stripHtml } from './helpers.mjs';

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
        describe(file, () => {
            for (const target of ALL_TARGETS) {
                it(`${from} -> ${target}`, async () => {
                    const input = await readExample(file);
                    const output = await convert(input, target, { from, quality: 'fast' });
                    await assertConversion(output, target, probe, `${file} -> ${target}`);
                });
            }

            // 不传 from 时，二进制按魔数识别、文本按内容嗅探 html/md
            it(`自动识别源格式 -> md`, async () => {
                const output = await convert(await readExample(file), 'md', { quality: 'fast' });
                assert.equal(typeof output, 'string');
                assert.ok(stripHtml(output).includes(probe), `自动识别后缺少关键文本「${probe}」`);
            });
        });
    }
});

describe('convert: 表格内容保留', () => {
    it('xlsx -> md/html/docx 保留合并单元格表头', async () => {
        const input = await readExample('销售分析表 副本.xlsx');

        const md = await convert(input, 'md', { from: 'xlsx' });
        assert.match(md, /<table>/);
        assert.match(md, /colspan="8"/);

        const html = await convert(input, 'html', { from: 'xlsx' });
        assert.match(html, /<table/);
        assert.ok(stripHtml(html).includes('销售数据'));

        const docx = await convert(input, 'docx', { from: 'xlsx' });
        const { blocks } = await docxToJson(docx);
        assert.ok(blocks.some((block) => block.type === 'table'), 'docx 中应含表格块');
    });
});

describe('convert: PPTX 示例', () => {
    const file = '企业微信应用介绍.pptx';
    const probe = '企业微信应用介绍';

    for (const target of ['md', 'docx', 'pdf']) {
        it(`pptx -> ${target}`, async () => {
            const output = await convert(await readExample(file), target, { from: 'pptx' });
            await assertConversion(output, target, probe, `${file} -> ${target}`);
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
    });
});

describe('convert: 100MB 扫描版 PDF 示例（按页子集转换）', () => {
    const file = '最新【人教版】9年级数学课本•上册.pdf';

    it('pdfInfo 可读取大文件页数', async () => {
        const info = await pdfInfo(await readExample(file));
        assert.ok(info.pageCount > 100, `页数异常：${info.pageCount}`);
    });

    it('拆分前两页 -> md/html 保留页面图像', async () => {
        const [part] = await splitPdf(await readExample(file), [[1, 2]]);
        assertMagic(part, '%PDF-', '拆分后的 PDF');
        assert.equal((await pdfInfo(part)).pageCount, 2);

        const md = await convert(part, 'md', { from: 'pdf', quality: 'fast' });
        assert.ok(md.includes('data:image/png;base64,'), '扫描页应转成内嵌图片');

        const html = await convert(part, 'html', { from: 'pdf', quality: 'fast' });
        assert.match(html, /<img\s/i, '扫描页应转成 <img>');
    });
});

describe('convert: Node 下的输入形态与落盘', () => {
    it('Buffer / base64 / data URL 三种输入得到同样的结果', async () => {
        const input = await readExample('规范.docx');
        const fromBuffer = await convert(input, 'html', { from: 'docx' });
        const base64 = input.toString('base64');

        assert.equal(await convert(base64, 'html', { from: 'docx' }), fromBuffer);
        assert.equal(await convert(`data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${base64}`, 'html', { from: 'docx' }), fromBuffer);
    });

    it('产物可通过 fs.writeFile 落盘并再次解析', async () => {
        const dir = await mkdtemp(path.join(os.tmpdir(), 'jdoc-node-'));
        try {
            const target = path.join(dir, '规范.docx');
            const bytes = await convert(await readExample('规范.md'), 'docx', { from: 'md' });
            await writeFile(target, bytes);

            const { text } = await docxToJson(await readFile(target));
            assert.ok(text.includes('前端编码规范'));
        } finally {
            await rm(dir, { recursive: true, force: true });
        }
    });
});
