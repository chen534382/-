/**
 * 扩展功能自检：新增公式函数、工作表保护、打印 HTML 生成、模块注册。
 * 运行方式：node tests/extended.test.js
 */
global.window = global;
require('../src/js/model.js');
require('../src/js/formula.js');
require('../src/js/ext-print.js');
require('../src/js/ext-convert.js');
require('../src/js/ext-protect.js');

const M = global.SheetModel;
const FE = global.FormulaEngine;

function assert(cond, msg) {
  if (cond) console.log('PASS: ' + msg);
  else { console.error('FAIL: ' + msg); process.exitCode = 1; }
}

/* ---------- 新增函数 ---------- */
const wb = new M.Workbook();
const s = wb.activeSheet;
s.setValue(0, 0, 10);
s.setValue(1, 0, 20);
s.setValue(2, 0, 30);
s.setValue(0, 1, '=SUMIF(A1:A3,">=20")');
s.setValue(1, 1, '=COUNTIF(A1:A3,">=20")');
s.setValue(2, 1, '=IFERROR(1/0,"出错")');
s.setValue(3, 1, '=LEFT("中文测试",2)');
s.setValue(4, 1, '=RIGHT("abcdef",2)');
s.setValue(5, 1, '=MID("abcdef",2,3)');
s.setValue(6, 1, '=VLOOKUP(20,A1:B3,1)');
s.setValue(7, 1, '=MEDIAN(A1:A3)');
s.setValue(8, 1, '=IF(A1>5,"是","否")');
const r = FE.evaluateAll(wb);
assert(r['Sheet1!B1'] === 50, 'SUMIF 条件求和 => ' + r['Sheet1!B1']);
assert(r['Sheet1!B2'] === 2, 'COUNTIF 条件计数 => ' + r['Sheet1!B2']);
assert(r['Sheet1!B3'] === '出错', 'IFERROR 捕获除零 => ' + r['Sheet1!B3']);
assert(r['Sheet1!B4'] === '中文', 'LEFT 中文截取 => ' + r['Sheet1!B4']);
assert(r['Sheet1!B5'] === 'ef', 'RIGHT => ' + r['Sheet1!B5']);
assert(r['Sheet1!B6'] === 'bcd', 'MID => ' + r['Sheet1!B6']);
assert(r['Sheet1!B7'] === 20, 'VLOOKUP => ' + r['Sheet1!B7']);
assert(r['Sheet1!B8'] === 20, 'MEDIAN => ' + r['Sheet1!B8']);
assert(Array.isArray(FE.functionList) && FE.functionList.length > 25, '函数元数据清单已导出');

/* ---------- 工作表保护 ---------- */
s.setProtection('1234');
assert(s.protected && s.checkProtection('1234'), '保护开关与口令校验');
assert(!s.checkProtection('wrong'), '错误口令被拒绝');
assert(s.isLocked(0, 0), '受保护单元格默认锁定');
s.setCellUnlocked(0, 0, true);
assert(!s.isLocked(0, 0), '显式解锁后允许编辑');
assert(s.clearProtection('1234') && !s.protected, '口令正确可解除保护');
const restored = M.Workbook.fromJSON(JSON.parse(JSON.stringify(wb.toJSON())));
assert(restored.sheets[0].unlockedCells['A1'] === true, '解锁标记可序列化往返');

/* ---------- 打印 HTML ---------- */
const html = global.ExtPrint.buildPrintHTML(wb, r);
assert(html.indexOf('<table>') > 0, '打印 HTML 含表格结构');
assert(html.indexOf('中文') > 0, '打印 HTML 含单元格文本');
assert(html.indexOf('Sheet1') > 0, '打印 HTML 含工作表名');
assert(html.indexOf('page-break-after') > 0, '打印 HTML 支持分页');

/* ---------- 模块注册 ---------- */
assert(typeof global.ExtPrint.printWorkbook === 'function', '打印模块已注册');
assert(typeof global.ExtConvert.openConverter === 'function', '转换模块已注册');
assert(typeof global.ExtProtect.openProtection === 'function', '保护模块已注册');

console.log('\n扩展功能自检完成。');
