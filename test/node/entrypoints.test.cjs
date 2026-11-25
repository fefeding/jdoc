const assert = require('node:assert/strict');
const fs = require('node:fs/promises');
const path = require('node:path');
const { describe, it } = require('node:test');
const jdoc = require('@fefeding/jdoc');

describe('published package: CommonJS entry point', () => {
    it('require() 暴露统一 API', () => {
        for (const name of ['convert', 'detectFormat', 'docxToJson', 'jsonToDocx', 'xlsxToJson', 'pptxToStandard', 'pdfToJson']) {
            assert.equal(typeof jdoc[name], 'function', `缺少 ${name}`);
        }
    });

    it('require() 后可用真实 DOCX 执行转换', async () => {
        const file = path.resolve(__dirname, '../../examples/规范.docx');
        const output = await jdoc.convert(await fs.readFile(file), 'html', { from: 'docx' });
        assert.match(output, /^<!DOCTYPE html>/i);
        assert.ok(output.includes('前端编码规范'));
    });
});
