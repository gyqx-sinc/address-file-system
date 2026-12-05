/* Node 端自测：与 Python 基线逐条对比，并做文件往返校验 */
'use strict';

const fs = require('fs');
const path = require('path');
const assert = require('assert');

const ROOT = path.resolve(__dirname, '..');
const WWW = path.join(ROOT, 'www', 'js');
const ZipUtil = require(path.join(WWW, 'zip.js'));
const XlsxUtil = require(path.join(WWW, 'xlsx.js'));
const DataUtil = require(path.join(WWW, 'data.js'));
const DocxUtil = require(path.join(WWW, 'docx.js'));

const FIXTURES = path.join(__dirname, 'fixtures');
const baseline = JSON.parse(fs.readFileSync(path.join(FIXTURES, 'baseline.json'), 'utf8'));

let passed = 0;
let failed = 0;
function check(name, fn) {
  try {
    fn();
    passed++;
    console.log('  PASS  ' + name);
  } catch (error) {
    failed++;
    console.log('  FAIL  ' + name + '\n        ' + error.message);
  }
}

function normalize(text) {
  return String(text == null ? '' : text).replace(/\r?\n/g, ' ').replace(/\s+/g, ' ').trim();
}

const files = fs.readdirSync(FIXTURES)
  .filter((name) => name.startsWith('sample-') && name.endsWith('.xlsx') && name !== 'sample-materials.xlsx');

console.log('\n== 1. 解析样例 Excel 并与 Python 基线对比 ==');
files.forEach((file) => {
  const buffer = fs.readFileSync(path.join(FIXTURES, file));
  const parsed = XlsxUtil.readXlsx(buffer);
  ['高一', '高二', '高三'].forEach((grade) => {
    const key = file + '::' + grade;
    const expected = baseline[key];
    check(key, () => {
      const result = DataUtil.processMatrix(parsed.matrix, parsed.merges, grade);
      assert.strictEqual(result.items.length, expected.count, '条数不一致');
      assert.strictEqual(result.exactCount, expected.exactCount, '需填写校平台数不一致');
      const stats = DataUtil.computeStats(result.items);
      expected.stats.forEach(([label, hours], index) => {
        assert.strictEqual(stats.rows[index].label, label);
        assert.ok(Math.abs(stats.rows[index].hours - hours) < 1e-9,
          label + ' 课时不一致：' + stats.rows[index].hours + ' vs ' + hours);
      });
      result.items.forEach((item, index) => {
        const want = expected.items[index];
        assert.strictEqual(normalize(item.time), normalize(want.time), 'time #' + index);
        assert.strictEqual(normalize(item.project), normalize(want.project), 'project #' + index);
        assert.strictEqual(normalize(item.activity), normalize(want.activity), 'activity #' + index);
        assert.strictEqual(normalize(item.year), normalize(want.year), 'year #' + index);
        assert.ok(Math.abs(item.hours - want.hours) < 1e-9, 'hours #' + index);
      });
    });
  });
});

console.log('\n== 2. 生成「需要的材料.xlsx」并可被自身重新读取 ==');
const sept = XlsxUtil.readXlsx(fs.readFileSync(path.join(FIXTURES, 'sample-sept.xlsx')));
const septResult = DataUtil.processMatrix(sept.matrix, sept.merges, '高一');
const materialsRows = DataUtil.materialsRows(septResult.items);
const materialsBuffer = XlsxUtil.writeXlsx(materialsRows, {
  sheetName: '需要的材料',
  headerRows: 1,
  colWidths: [6, 14, 24, 40, 22, 60]
});
fs.writeFileSync(path.join(FIXTURES, 'out-materials.xlsx'), materialsBuffer);

check('xlsx 往返单元格一致', () => {
  const back = XlsxUtil.readXlsx(materialsBuffer);
  assert.strictEqual(back.matrix.length, materialsRows.length);
  materialsRows.forEach((row, r) => {
    row.forEach((value, c) => {
      assert.strictEqual(String(back.matrix[r][c]), String(value),
        'r' + r + 'c' + c + ' = [' + back.matrix[r][c] + '] want [' + value + ']');
    });
  });
});

console.log('\n== 3. 生成 Word 文档并校验包结构 ==');
const names = DataUtil.documentNames(septResult.items);
const docItems = septResult.items.slice(0, 3).map((item, index) => Object.assign({}, item, {
  content: '这是第' + (index + 1) + '条测试感悟，用于验证 Word 生成、换行与特殊字符 & < > 的处理。'
}));
const docs = docItems.map((item) => DocxUtil.evaluationDocx(item, { withLabels: true }));
docs.forEach((bytes, index) => {
  fs.writeFileSync(path.join(FIXTURES, 'out-doc-' + index + '.docx'), bytes);
});
check('docx 包包含必要部件', () => {
  const zip = ZipUtil.unzip(docs[0]);
  ['[Content_Types].xml', '_rels/.rels', 'word/document.xml', 'word/styles.xml',
    'word/_rels/document.xml.rels', 'docProps/core.xml'].forEach((name) => {
    assert.ok(zip.has(name), '缺少 ' + name);
  });
  const xml = zip.text('word/document.xml');
  assert.ok(xml.includes('时间：'), '文档缺少时间标签');
  assert.ok(xml.includes('感悟：'), '文档缺少感悟标签');
  assert.ok(xml.includes('&amp;'), '特殊字符未转义');
});
check('docx 无标签模式', () => {
  const zip = ZipUtil.unzip(DocxUtil.evaluationDocx(docItems[0], { withLabels: false }));
  const xml = zip.text('word/document.xml');
  assert.ok(!xml.includes('时间：'), '无标签模式仍包含标签');
});

console.log('\n== 4. 文件命名去重与非法字符 ==');
check('documentNames 去重/净化', () => {
  const sample = [
    { time: '2026.9.1', activity: '主题班会' },
    { time: '2026.9.1', activity: '主题班会' },
    { time: '2026/9/2', activity: 'A:B*C?' }
  ];
  const list = DataUtil.documentNames(sample);
  assert.strictEqual(list.length, 3);
  assert.strictEqual(list[0], '2026.9.1主题班会.docx');
  assert.strictEqual(list[1], '2026.9.1主题班会(2).docx');
  assert.ok(!/[\\/:*?"<>|]/.test(list[2]), '文件名仍含非法字符：' + list[2]);
});

console.log('\n== 5. CSV 解析 ==');
check('CSV 引号/换行', () => {
  const rows = DataUtil.parseCsv('\uFEFF序号,活动起止,活动项目\n1,"2026.9.1",主题班会\n2,"含,逗号",集体活动\n');
  assert.deepStrictEqual(rows, [
    ['序号', '活动起止', '活动项目'],
    ['1', '2026.9.1', '主题班会'],
    ['2', '含,逗号', '集体活动']
  ]);
});

console.log('\n== 5.1 再次导入“需要的材料.xlsx” ==');
check('材料表可回读并保留已填内容', () => {
  const parsed = XlsxUtil.readXlsx(fs.readFileSync(path.join(FIXTURES, 'sample-materials.xlsx')));
  const result = DataUtil.processMatrix(parsed.matrix, parsed.merges, '高一');
  assert.strictEqual(result.items.length, 8, '材料表条数异常');
  assert.ok(result.items[0].content.length > 0, '未读取到已填写内容');
});

console.log('\n== 6. 压缩包批量写作 ==');
check('zip 多文件往返', () => {
  const archive = ZipUtil.zip([
    { name: '文档/一.docx', data: docs[0] },
    { name: '文档/二.docx', data: docs[1] }
  ]);
  fs.writeFileSync(path.join(FIXTURES, 'out-docs.zip'), archive);
  const back = ZipUtil.unzip(archive);
  assert.strictEqual(back.get('文档/一.docx').length, docs[0].length);
  assert.strictEqual(back.get('文档/二.docx').length, docs[1].length);
});

console.log('\n----------------------------------------');
console.log('通过：' + passed + '  失败：' + failed);
process.exit(failed ? 1 : 0);
