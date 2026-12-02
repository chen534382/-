/**
 * 新增功能自检：右键菜单模块、查找替换模块、PDF 互转数据转换、
 * 自动生成表格与图表、打印纸张/方向。
 * 运行方式：node tests/features.test.js
 */
global.window = global;
require('../src/js/model.js');
require('../src/js/formula.js');
require('../src/js/ext-print.js');
require('../src/js/ext-generate.js');
require('../src/js/ext-pdfconvert.js');
require('../src/js/ext-context.js');
require('../src/js/ext-find.js');

const M = global.SheetModel;
const FE = global.FormulaEngine;

function assert(cond, msg) {
  if (cond) console.log('PASS: ' + msg);
  else { console.error('FAIL: ' + msg); process.exitCode = 1; }
}

/* ---------- 模块注册 ---------- */
['ExtContext', 'ExtFind', 'ExtPDFConvert', 'ExtGenerate', 'ExtPrint'].forEach(name => {
  assert(typeof global[name] === 'object', name + ' 模块已注册');
});
assert(typeof global.ExtContext.showMenu === 'function' &&
  typeof global.ExtContext.openCellSettings === 'function', '右键菜单与单元格设置接口可用');
assert(typeof global.ExtFind.open === 'function', '查找替换接口可用');
assert(typeof global.ExtPrint.openPrintSettings === 'function', '打印设置接口可用');

/* ---------- 自动生成表格 ---------- */
const cells = global.ExtGenerate.makeCells('scores', 3, 0, 0);
assert(cells.length === 6 * 4, '生成表格含表头与 3 行数据：' + cells.length + ' 个单元格');
const wb = new M.Workbook();
cells.forEach(c => wb.activeSheet.setValue(c.r, c.c, c.v));
const result = FE.evaluateAll(wb);
assert(result['Sheet1!E2'] === 65 + 60 + 70, '生成表格的 SUM 公式可计算：' + result['Sheet1!E2']);
assert(result['Sheet1!F2'] > 60, '生成表格的 AVERAGE 公式可计算：' + result['Sheet1!F2']);
assert(cells.some(c => c.v === '=D2*E2') === false, '成绩模板不含销售模板公式');

/* ---------- 自动生成图表 ---------- */
const chartData = {
  labels: ['一月', '二月', '三月'],
  series: [{ name: '销售额', values: [10, 20, 30] }],
  width: 640, height: 320
};
const bar = global.ExtGenerate.buildSVG(Object.assign({ type: 'bar' }, chartData));
const line = global.ExtGenerate.buildSVG(Object.assign({ type: 'line' }, chartData));
const pie = global.ExtGenerate.buildSVG(Object.assign({ type: 'pie' }, chartData));
assert(bar.indexOf('<svg') === 0 && bar.indexOf('<rect') > 0, '柱状图 SVG 含柱形');
assert(line.indexOf('<polyline') > 0, '折线图 SVG 含折线');
assert(pie.indexOf('<path') > 0, '饼图 SVG 含扇区');
assert(bar.indexOf('一月') > 0, '图表包含分类名称');
assert(bar.indexOf('&') < 0 || bar.indexOf('&amp;') >= 0, '图表文本已转义');

/* ---------- PDF 转表格 ---------- */
const pdfWb = global.ExtPDFConvert.textToWorkbook('产品\t数量\n笔记本\t12\n鼠标\t30', 'PDF文本');
assert(pdfWb.sheets[0].cell(0, 0, false).v === '产品', 'PDF 文本按制表符分列');
assert(pdfWb.sheets[0].cell(2, 1, false).v === '30', 'PDF 文本逐行写入');

/* ---------- 打印纸张与方向 ---------- */
const htmlA5 = global.ExtPrint.buildPrintHTML(wb, result, { pageSize: 'A5', landscape: true });
assert(htmlA5.indexOf('landscape A5') > 0, '打印 HTML 含横向 A5 设置');
const htmlDefault = global.ExtPrint.buildPrintHTML(wb, result, {});
assert(htmlDefault.indexOf('size: A4') > 0, '默认纸张为 A4');
assert(global.ExtPrint.currentPrintOptions().pageSize === 'A4', '打印设置可读取');

/* ---------- 合并 / 拆分单元格 ---------- */
const mergeWb = new M.Workbook();
const mergeSheet = mergeWb.activeSheet;
mergeSheet.setValue(0, 0, '合并标题');
mergeSheet.setValue(0, 1, '应被清空');
mergeSheet.setValue(1, 0, '第二行');
const area = mergeSheet.mergeCells({ r1: 0, c1: 0, r2: 0, c2: 2 });
assert(area && mergeSheet.merges.length === 1, '合并选区生成 1 个合并区域');
assert(!mergeSheet.cell(0, 1, false) || mergeSheet.cell(0, 1, false).v === '', '合并后只保留左上角内容');
assert(mergeSheet.isMergeCovered(0, 1) && !mergeSheet.isMergeCovered(0, 0), '合并区非锚点被覆盖');
assert(mergeSheet.mergeAnchor(0, 2).c === 0, '合并区内单元格映射到左上角');
mergeSheet.mergeCells({ r1: 0, c1: 0, r2: 1, c2: 2 });
assert(mergeSheet.merges.length === 1 && mergeSheet.merges[0].r2 === 1, '再次合并替换重叠的旧区域');
const mergeJson = JSON.parse(JSON.stringify(mergeWb.toJSON()));
const mergeRestored = M.Workbook.fromJSON(mergeJson);
assert(mergeRestored.sheets[0].merges.length === 1 &&
  mergeRestored.sheets[0].merges[0].c2 === 2, '合并区域可序列化往返');
assert(mergeRestored.sheets[0].mergeAt(1, 1) !== null, '往返后仍能查询到合并区域');
mergeSheet.insertRow(0);
assert(mergeSheet.merges.length === 1 &&
  mergeSheet.merges[0].r1 === 1 && mergeSheet.merges[0].r2 === 2, '插入行后合并区域整体下移');
const removed = mergeSheet.unmergeAt(2, 1);
assert(removed && mergeSheet.merges.length === 0, '拆分移除合并区域');

/* ---------- 小数位与边框线型 ---------- */
assert(M.formatDisplay(3.14159, { fmt: 'number', decimals: 0 }) === '3', '小数位 0 显示整数');
assert(M.formatDisplay(3.14159, { fmt: 'number', decimals: 4 }) === '3.1416', '小数位 4 四舍五入');
assert(M.formatDisplay(0.256, { fmt: 'percent', decimals: 1 }) === '25.6%', '百分比支持指定小数位');
assert(M.formatDisplay(12, { fmt: 'general', decimals: 3 }) === '12.000', '常规格式也支持固定小数位');
assert(M.BORDER_WIDTHS.indexOf('medium') >= 0, '边框线型包含中等粗细');

console.log('新增功能自检完成。');
