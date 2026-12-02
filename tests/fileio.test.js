/** 临时验证脚本：xlsx 样式与公式往返（不会进入最终程序） */
global.window = global;

// 用 vm 模拟浏览器环境加载 UMD 脚本（避免 Node 的 CommonJS 分支去找 cpexcel.js）
const fs = require('fs');
const vm = require('vm');
const sandbox = { console, Uint8Array, ArrayBuffer, Date, Math, JSON, TextDecoder, TextEncoder };
sandbox.window = sandbox;
sandbox.self = sandbox;
vm.createContext(sandbox);
vm.runInContext(fs.readFileSync('./src/vendor/xlsx.min.js', 'utf8'), sandbox, { filename: 'xlsx.min.js' });
global.XLSX = sandbox.XLSX;
if (!global.XLSX) throw new Error('XLSX 全局未正确加载');
require('../src/js/model.js');
require('../src/js/formula.js');
require('../src/js/fileio.js');

const M = global.SheetModel;
const FE = global.FormulaEngine;
const IO = global.FileIO;

function assert(cond, msg) {
  if (!cond) { console.error('FAIL: ' + msg); process.exitCode = 1; }
  else console.log('PASS: ' + msg);
}

const wb = new M.Workbook();
wb.sheets[0].name = '数据';
const s = wb.activeSheet;
s.setValue(0, 0, 10);
s.setValue(1, 0, 20);
s.setValue(0, 1, '=A1+A2');
s.cell(0, 0, true).s.bold = true;
s.cell(0, 0, true).s.bg = '#fff2cc';
s.cell(0, 0, true).s.align = 'center';
s.cell(0, 0, true).s.border = true;
s.cell(0, 0, true).s.fmt = 'currency';

const evalMap = FE.evaluateAll(wb);
const buffer = IO.buildXLSX(wb, evalMap);
console.log('生成 xlsx 字节数:', buffer.byteLength || buffer.length);

// 模拟主进程补全样式
const tempXlsx = './tests/_roundtrip.xlsx';
fs.writeFileSync(tempXlsx, Buffer.from(buffer));
const styleMap = require('../style-reader').readStyles(tempXlsx);
fs.unlinkSync(tempXlsx);
const back = IO.readArrayBuffer(buffer, 'test.xlsx', styleMap);
assert(back.sheets.length === 1 && back.sheets[0].name === '数据', '工作表名往返');
assert(back.sheets[0].getValue(0, 0) === 10, '数值往返');
assert(back.sheets[0].getValue(1, 0) === 20, '数值往返 2');
assert(back.sheets[0].getValue(0, 1) === '=A1+A2', '公式往返');

const c = back.sheets[0].cell(0, 0, false);
assert(c.s.bold === true, '加粗往返');
assert(c.s.align === 'center', '对齐往返');
assert(c.s.border === true, '边框往返');
assert(c.s.fmt === 'currency', '数字格式往返');
console.log('读回的填充色:', c.s.bg);

const csv = IO.buildCSV(wb, evalMap, 0);
assert(csv.indexOf('30') >= 0, 'CSV 导出包含公式计算结果 30');
console.log('CSV 内容:', JSON.stringify(csv.slice(0, 40)));

console.log('\n文件 IO 自检完成。');
