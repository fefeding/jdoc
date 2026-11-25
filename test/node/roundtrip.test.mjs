import assert from 'node:assert/strict';
import { describe, it } from 'node:test';
import { convert, docxToJson, jsonToDocx, jsonToPptx, jsonToXlsx, pptxToStandard, xlsxToJson } from '@fefeding/jdoc';
import { readExample } from './helpers.mjs';

describe('round-trip: 原生解析 -> 生成 -> 解析', () => {
    it('DOCX：块数与正文保持一致', async () => {
        const source = await readExample('规范.docx');
        const doc = await docxToJson(source, { assets: 'extract' });
        const regenerated = await jsonToDocx(doc);
        const back = await docxToJson(regenerated);

        assert.equal(back.blocks.length, doc.blocks.length);
        assert.ok(back.text.includes('前端编码规范'));
        assert.equal(back.assets?.length ?? 0, doc.assets?.length ?? 0);
    });

    it('XLSX：工作表名、行数与首格文本保持一致', async () => {
        const source = await readExample('销售分析表 副本.xlsx');
        const book = await xlsxToJson(source);
        const regenerated = await jsonToXlsx(book);
        const back = await xlsxToJson(regenerated);

        assert.deepEqual(back.sheets.map((sheet) => sheet.name), book.sheets.map((sheet) => sheet.name));
        assert.equal(back.sheets[0].rows.length, book.sheets[0].rows.length);

        const firstText = (book) => book.sheets[0].rows[0].cells[0].richText?.[0]?.text ?? '';
        assert.equal(firstText(back), firstText(book));
        assert.ok(firstText(back).includes('2026 年度产品销售明细表'));
    });

    it('PPTX：页数与首页文本保持一致', async () => {
        const source = await readExample('企业微信应用介绍.pptx');
        const doc = await pptxToStandard(source);
        const regenerated = await jsonToPptx(doc);
        const back = await pptxToStandard(regenerated);

        assert.equal(back.slides.length, doc.slides.length);
        assert.ok(JSON.stringify(back.slides).includes('企业微信应用介绍'));
    });
});

describe('round-trip: convert() 跨格式链路', () => {
    it('MD -> DOCX -> MD 保留标题与正文', async () => {
        const md = await convert(await readExample('规范.md'), 'md', { from: 'md' });
        const docx = await convert(md, 'docx', { from: 'md' });
        const back = await convert(docx, 'md', { from: 'docx' });

        assert.match(back, /^# 前端编码规范/m);
        assert.ok(back.includes('本规范以'));
    });

    it('DOCX -> PDF -> MD 生成可解析的 PDF', async () => {
        const pdf = await convert(await readExample('规范.docx'), 'pdf', { from: 'docx' });
        const md = await convert(pdf, 'md', { from: 'pdf', quality: 'fast' });

        assert.ok(md.includes('前端编码规范'));
    });
});
