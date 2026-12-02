/**
 * 临时验证脚本（打包前自检，不会进入最终程序）
 * 用 Node 模拟 window，验证数据模型与公式引擎。
 */
global.window = global;
require('../src/js/model.js');
require('../src/js/formula.js');

const M = global.SheetModel;
const FE = global.FormulaEngine;

function assert(cond, msg) {
  if (!cond) { console.error('FAIL: ' + msg); process.exitCode = 1; }
  else console.log('PASS: ' + msg);
}

// 基本地址转换
assert(M.colToLetter(0) === 'A' && M.colToLetter(25) === 'Z' && M.colToLetter(26) === 'AA', '列号转字母');
assert(M.letterToCol('AA') === 26 && M.letterToCol('A') === 0, '字母转列号');
assert(M.addr(0, 0) === 'A1' && M.addr(1, 2) === 'C2', '地址生成');

const wb = new M.Workbook();
const s = wb.activeSheet;
s.setValue(0, 0, 10);
s.setValue(1, 0, 20);
s.setValue(2, 0, 30);
s.setValue(0, 1, '=SUM(A1:A3)');
s.setValue(1, 1, '=AVERAGE(A1:A3)');
s.setValue(2, 1, '=MAX(A1:A3)-MIN(A1:A3)');
s.setValue(3, 1, '=IF(A1>5,"yes","no")');
s.setValue(4, 1, '=ROUND(A1/3,2)');
s.setValue(5, 1, '=CONCAT("x","y",A1)');
s.setValue(6, 1, '=A1*B1+2');
s.setValue(7, 1, '=SUMPRODUCT(A1:A3,A1:A3)');

const r = FE.evaluateAll(wb);
assert(r['Sheet1!B1'] === 60, 'SUM 区域求和 => ' + r['Sheet1!B1']);
assert(r['Sheet1!B2'] === 20, 'AVERAGE => ' + r['Sheet1!B2']);
assert(r['Sheet1!B3'] === 20, 'MAX-MIN => ' + r['Sheet1!B3']);
assert(r['Sheet1!B4'] === 'yes', 'IF 文本 => ' + r['Sheet1!B4']);
assert(r['Sheet1!B5'] === 3.33, 'ROUND => ' + r['Sheet1!B5']);
assert(r['Sheet1!B6'] === 'xy10', 'CONCAT => ' + r['Sheet1!B6']);
assert(r['Sheet1!B7'] === 602, '混合运算（B1 本身是公式 SUM=60）=> ' + r['Sheet1!B7']);
assert(r['Sheet1!B8'] === 1400, 'SUMPRODUCT => ' + r['Sheet1!B8']);

// 跨表引用
wb.addSheet();
wb.renameSheet(1, '数据');
wb.sheets[1].setValue(0, 0, 7);
s.setValue(8, 1, '=数据!A1*2');
const r2 = FE.evaluateAll(wb);
assert(r2['Sheet1!B9'] === 14, '跨表引用 => ' + r2['Sheet1!B9']);

// 循环引用
s.setValue(9, 1, '=B11');
s.setValue(10, 1, '=B10');
const r3 = FE.evaluateAll(wb);
assert(r3['Sheet1!B10'] === '#CIRC!' || r3['Sheet1!B11'] === '#CIRC!', '循环引用检测');

// 除零
s.setValue(11, 1, '=1/0');
assert(FE.evaluateAll(wb)['Sheet1!B12'] === '#DIV/0!', '除零错误');

// 工作簿序列化往返
const clone = M.Workbook.fromJSON(JSON.parse(JSON.stringify(wb.toJSON())));
assert(clone.sheets.length === 2 && clone.sheets[1].name === '数据', '工作簿序列化往返');

console.log('\n自检完成。');
