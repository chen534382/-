/**
 * formula.js —— 轻量公式引擎
 * ------------------------------------------------------------
 * 纯 JavaScript 实现，不引入任何第三方计算库，无网络请求。
 *
 * 支持：
 *   - 单元格引用：A1、$A$1、Sheet1!A1、'我的表'!A1
 *   - 区域引用：A1:A10、Sheet1!A1:B5
 *   - 运算：+ - * / ^ & % = <> < > <= >=
 *   - 函数：SUM AVERAGE MIN MAX COUNT COUNTA IF ROUND ABS SQRT
 *           POWER MOD INT LEN UPPER LOWER TRIM CONCAT AND OR NOT
 *           SUMPRODUCT PI
 *   - 循环引用检测：返回 #CIRC!
 *
 * 实现思路：词法分析 -> 递归下降解析 -> 求值。
 * 每次数据变更后调用 evaluateAll() 重算整张工作簿，规模很小，足够稳定。
 */

(function (global) {
  'use strict';

  const ERR = {
    DIV0: '#DIV/0!',
    VALUE: '#VALUE!',
    REF: '#REF!',
    NAME: '#NAME?',
    CIRC: '#CIRC!',
    NUM: '#NUM!',
    NA: '#N/A',
    ERROR: '#ERROR!'
  };

  const ERROR_RE = /^#(DIV\/0!|VALUE!|REF!|NAME\?|CIRC!|NUM!|N\/A|ERROR!)$/;

  function isError(v) {
    return typeof v === 'string' && ERROR_RE.test(v);
  }

  /** 转为数值；无法转换返回 NaN */
  function toNumber(v) {
    if (v === null || v === undefined || v === '') return 0;
    if (typeof v === 'boolean') return v ? 1 : 0;
    if (typeof v === 'number') return v;
    if (typeof v === 'string') {
      const n = Number(v.trim());
      return isNaN(n) ? NaN : n;
    }
    return NaN;
  }

  /** 转为文本 */
  function toStringValue(v) {
    if (v === null || v === undefined) return '';
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    return String(v);
  }

  /** 判定条件真假 */
  function isTrue(v) {
    if (typeof v === 'boolean') return v;
    const n = toNumber(v);
    if (!isNaN(n) && v !== '') return n !== 0;
    const s = toStringValue(v).toUpperCase();
    return s !== '' && s !== 'FALSE';
  }

  /** 比较两个值，返回 -1 / 0 / 1 */
  function compareValues(a, b) {
    const na = toNumber(a), nb = toNumber(b);
    const bothNumeric = !isNaN(na) && !isNaN(nb) && a !== '' && b !== '';
    if (bothNumeric) return na < nb ? -1 : (na > nb ? 1 : 0);
    const sa = toStringValue(a).toUpperCase();
    const sb = toStringValue(b).toUpperCase();
    return sa < sb ? -1 : (sa > sb ? 1 : 0);
  }

  /* ---------------------------------------------------------------- */
  /* 词法分析                                                          */
  /* ---------------------------------------------------------------- */
  function tokenize(source) {
    const tokens = [];
    let i = 0;
    const len = source.length;

    while (i < len) {
      const ch = source[i];

      // 空白
      if (/\s/.test(ch)) { i++; continue; }

      // 字符串常量："..." ，内部 "" 表示转义引号
      if (ch === '"') {
        let j = i + 1, s = '';
        while (j < len) {
          if (source[j] === '"') {
            if (source[j + 1] === '"') { s += '"'; j += 2; continue; }
            break;
          }
          s += source[j++];
        }
        if (source[j] !== '"') throw new Error('字符串未闭合');
        tokens.push({ t: 'str', v: s });
        i = j + 1;
        continue;
      }

      // 带引号的工作表名：'Sheet 1'!A1
      if (ch === "'") {
        let j = i + 1, s = '';
        while (j < len) {
          if (source[j] === "'") {
            if (source[j + 1] === "'") { s += "'"; j += 2; continue; }
            break;
          }
          s += source[j++];
        }
        if (source[j] !== "'") throw new Error('工作表名称未闭合');
        i = j + 1;
        if (source[i] === '!') { i++; tokens.push({ t: 'sheet', v: s }); }
        else tokens.push({ t: 'str', v: s });
        continue;
      }

      // 数字
      if (/[0-9.]/.test(ch)) {
        let j = i;
        while (j < len && /[0-9.]/.test(source[j])) j++;
        const raw = source.slice(i, j);
        const n = Number(raw);
        if (isNaN(n)) throw new Error('数字格式错误：' + raw);
        tokens.push({ t: 'num', v: n });
        i = j;
        continue;
      }

      // 标识符（函数名 / 单元格地址 / 常量 / 未加引号的工作表名）
      if (/[A-Za-z_$\u4e00-\u9fa5]/.test(ch)) {
        let j = i;
        while (j < len && /[A-Za-z0-9_$.$\u4e00-\u9fa5]/.test(source[j])) j++;
        const text = source.slice(i, j);
        i = j;
        // 形如 Sheet1!A1 或 数据!A1：把前一段识别为工作表名
        if (source[i] === '!') {
          i++;
          tokens.push({ t: 'sheet', v: text });
        } else {
          tokens.push({ t: 'id', v: text });
        }
        continue;
      }

      // 双字符运算符
      const two = source.slice(i, i + 2);
      if (two === '<>' || two === '<=' || two === '>=') {
        tokens.push({ t: 'op', v: two });
        i += 2;
        continue;
      }

      // 单字符运算符与分隔符
      if ('+-*/^&%()!,:=>;<'.indexOf(ch) >= 0) {
        tokens.push({ t: 'op', v: ch });
        i++;
        continue;
      }

      throw new Error('无法识别的字符：' + ch);
    }

    tokens.push({ t: 'eof', v: '' });
    return tokens;
  }

  /* ---------------------------------------------------------------- */
  /* 递归下降解析器                                                     */
  /* ---------------------------------------------------------------- */
  function Parser(tokens, ctx) {
    this.tokens = tokens;
    this.pos = 0;
    this.ctx = ctx;
  }

  Parser.prototype.peek = function () { return this.tokens[this.pos]; };
  Parser.prototype.next = function () { return this.tokens[this.pos++]; };
  Parser.prototype.expect = function (value) {
    const tk = this.next();
    if (tk.v !== value) throw new Error('应为 ' + value);
    return tk;
  };

  Parser.prototype.parse = function () {
    const value = this.expression();
    if (this.peek().t !== 'eof') throw new Error('公式末尾有多余内容');
    return value;
  };

  /** 比较运算（最低优先级） */
  Parser.prototype.expression = function () {
    let left = this.concat();
    while (this.peek().t === 'op' && ['=', '<>', '<', '>', '<=', '>='].indexOf(this.peek().v) >= 0) {
      const op = this.next().v;
      const right = this.concat();
      if (isError(left)) return left;
      if (isError(right)) return right;
      const cmp = compareValues(left, right);
      if (op === '=') left = cmp === 0;
      else if (op === '<>') left = cmp !== 0;
      else if (op === '<') left = cmp < 0;
      else if (op === '>') left = cmp > 0;
      else if (op === '<=') left = cmp <= 0;
      else left = cmp >= 0;
    }
    return left;
  };

  /** 文本连接 & */
  Parser.prototype.concat = function () {
    let left = this.additive();
    while (this.peek().t === 'op' && this.peek().v === '&') {
      this.next();
      const right = this.additive();
      if (isError(left)) return left;
      if (isError(right)) return right;
      left = toStringValue(left) + toStringValue(right);
    }
    return left;
  };

  Parser.prototype.additive = function () {
    let left = this.multiplicative();
    while (this.peek().t === 'op' && (this.peek().v === '+' || this.peek().v === '-')) {
      const op = this.next().v;
      const right = this.multiplicative();
      if (isError(left)) return left;
      if (isError(right)) return right;
      const a = toNumber(left), b = toNumber(right);
      if (isNaN(a) || isNaN(b)) return ERR.VALUE;
      left = op === '+' ? a + b : a - b;
    }
    return left;
  };

  Parser.prototype.multiplicative = function () {
    let left = this.power();
    while (this.peek().t === 'op' && (this.peek().v === '*' || this.peek().v === '/')) {
      const op = this.next().v;
      const right = this.power();
      if (isError(left)) return left;
      if (isError(right)) return right;
      const a = toNumber(left), b = toNumber(right);
      if (isNaN(a) || isNaN(b)) return ERR.VALUE;
      if (op === '/' && b === 0) return ERR.DIV0;
      left = op === '*' ? a * b : a / b;
    }
    return left;
  };

  /** 幂运算（右结合） */
  Parser.prototype.power = function () {
    const left = this.unary();
    if (this.peek().t === 'op' && this.peek().v === '^') {
      this.next();
      const right = this.power();
      if (isError(left)) return left;
      if (isError(right)) return right;
      const a = toNumber(left), b = toNumber(right);
      if (isNaN(a) || isNaN(b)) return ERR.VALUE;
      return Math.pow(a, b);
    }
    return left;
  };

  Parser.prototype.unary = function () {
    const tk = this.peek();
    if (tk.t === 'op' && (tk.v === '-' || tk.v === '+')) {
      this.next();
      const v = this.unary();
      if (isError(v)) return v;
      const n = toNumber(v);
      return isNaN(n) ? ERR.VALUE : (tk.v === '-' ? -n : n);
    }
    return this.postfix();
  };

  /** 百分号后缀：50% -> 0.5 */
  Parser.prototype.postfix = function () {
    let v = this.primary();
    while (this.peek().t === 'op' && this.peek().v === '%') {
      this.next();
      if (isError(v)) return v;
      const n = toNumber(v);
      v = isNaN(n) ? ERR.VALUE : n / 100;
    }
    return v;
  };

  Parser.prototype.primary = function () {
    const tk = this.next();

    if (tk.t === 'num') return tk.v;
    if (tk.t === 'str') return tk.v;

    if (tk.v === '(') {
      const v = this.expression();
      this.expect(')');
      return v;
    }

    if (tk.t === 'id' || tk.t === 'sheet') {
      const upper = tk.v.toUpperCase();

      // 常量
      if (upper === 'TRUE') return true;
      if (upper === 'FALSE') return false;

      // 函数调用
      if (tk.t === 'id' && this.peek().v === '(') {
        this.next();
        const args = [];
        if (this.peek().v !== ')') {
          args.push(this.expression());
          while (this.peek().v === ',') {
            this.next();
            args.push(this.expression());
          }
        }
        this.expect(')');
        return callFunction(upper, args);
      }

      // 单元格 / 区域引用
      let sheetName = null;
      let refText = tk.v;
      if (tk.t === 'sheet') {
        sheetName = tk.v;
        const nextTk = this.next();
        if (nextTk.t !== 'id') throw new Error('工作表名后应为单元格地址');
        refText = nextTk.v;
      }

      const m = /^\$?([A-Za-z]+)\$?(\d+)$/.exec(refText);
      if (!m) throw new Error('无法识别的名称：' + refText);

      const col = this.ctx.letterToCol(m[1]);
      const row = parseInt(m[2], 10) - 1;

      // 区域引用 A1:B10
      if (this.peek().v === ':') {
        this.next();
        const endTk = this.next();
        const m2 = /^\$?([A-Za-z]+)\$?(\d+)$/.exec(endTk.v);
        if (!m2) throw new Error('区域地址格式错误');
        const col2 = this.ctx.letterToCol(m2[1]);
        const row2 = parseInt(m2[2], 10) - 1;
        const r1 = Math.min(row, row2), r2 = Math.max(row, row2);
        const c1 = Math.min(col, col2), c2 = Math.max(col, col2);
        return this.ctx.getRange(sheetName, r1, c1, r2, c2);
      }

      return this.ctx.getCell(sheetName, row, col);
    }

    throw new Error('公式语法错误');
  };

  /* ---------------------------------------------------------------- */
  /* 内置函数                                                          */
  /* ---------------------------------------------------------------- */

  /** 展开区域数组（支持多层嵌套） */
  function flatten(args) {
    const out = [];
    args.forEach(a => {
      if (Array.isArray(a)) out.push(...flatten(a));
      else out.push(a);
    });
    return out;
  }

  /** 取出可参与数值计算的值 */
  function numericValues(list) {
    return list.filter(v => {
      if (v === '' || v === null || v === undefined) return false;
      if (typeof v === 'boolean') return true;
      return !isNaN(toNumber(v)) && !isError(v);
    }).map(v => typeof v === 'boolean' ? (v ? 1 : 0) : toNumber(v));
  }

  function sumValues(list) {
    return numericValues(list).reduce((a, b) => a + b, 0);
  }

  const FUNCTIONS = {
    SUM: (a) => sumValues(flatten(a)),
    AVERAGE: (a) => {
      const nums = numericValues(flatten(a));
      return nums.length ? nums.reduce((x, y) => x + y, 0) / nums.length : ERR.DIV0;
    },
    MIN: (a) => {
      const nums = numericValues(flatten(a));
      return nums.length ? Math.min(...nums) : 0;
    },
    MAX: (a) => {
      const nums = numericValues(flatten(a));
      return nums.length ? Math.max(...nums) : 0;
    },
    COUNT: (a) => numericValues(flatten(a)).length,
    COUNTA: (a) => flatten(a).filter(v => v !== '' && v !== null && v !== undefined).length,
    IF: (a) => isTrue(a[0]) ? a[1] : (a.length > 2 ? a[2] : false),
    ROUND: (a) => {
      const n = toNumber(a[0]);
      const p = a.length > 1 ? toNumber(a[1]) : 0;
      if (isNaN(n) || isNaN(p)) return ERR.VALUE;
      const f = Math.pow(10, p);
      return Math.round(n * f) / f;
    },
    ABS: (a) => Math.abs(toNumber(a[0])),
    SQRT: (a) => {
      const n = toNumber(a[0]);
      return n < 0 ? ERR.NUM : Math.sqrt(n);
    },
    POWER: (a) => Math.pow(toNumber(a[0]), toNumber(a[1])),
    MOD: (a) => {
      const b = toNumber(a[1]);
      return b === 0 ? ERR.DIV0 : toNumber(a[0]) % b;
    },
    INT: (a) => Math.floor(toNumber(a[0])),
    LEN: (a) => toStringValue(a[0]).length,
    UPPER: (a) => toStringValue(a[0]).toUpperCase(),
    LOWER: (a) => toStringValue(a[0]).toLowerCase(),
    TRIM: (a) => toStringValue(a[0]).trim(),
    CONCAT: (a) => flatten(a).map(toStringValue).join(''),
    CONCATENATE: (a) => flatten(a).map(toStringValue).join(''),
    AND: (a) => flatten(a).every(isTrue),
    OR: (a) => flatten(a).some(isTrue),
    NOT: (a) => !isTrue(a[0]),
    PI: () => Math.PI,
    SUMPRODUCT: (a) => {
      // 逐项对应相乘再求和；先展平区域，避免拿到二维数组中的整行
      const arrays = a.map(x => flatten([x]));
      if (arrays.length === 0) return 0;
      const len = Math.min(...arrays.map(x => x.length));
      let total = 0;
      for (let i = 0; i < len; i++) {
        let prod = 1;
        for (let j = 0; j < arrays.length; j++) {
          prod *= toNumber(arrays[j][i]);
        }
        if (!isNaN(prod)) total += prod;
      }
      return total;
    },

    /* ---- 统计与条件计算 ---- */
    COUNTIF: (a) => {
      const list = flatten([a[0]]);
      const criterion = a[1];
      return list.filter(v => matchCriterion(v, criterion)).length;
    },
    SUMIF: (a) => {
      const list = flatten([a[0]]);
      const criterion = a[1];
      const sumList = a.length > 2 ? flatten([a[2]]) : list;
      let total = 0;
      list.forEach((v, i) => {
        if (matchCriterion(v, criterion)) total += toNumber(sumList[i]);
      });
      return total;
    },
    MEDIAN: (a) => {
      const nums = numericValues(flatten(a)).sort((x, y) => x - y);
      if (!nums.length) return ERR.NUM;
      const mid = Math.floor(nums.length / 2);
      return nums.length % 2 ? nums[mid] : (nums[mid - 1] + nums[mid]) / 2;
    },
    COUNTBLANK: (a) => flatten(a).filter(v => v === '' || v === null || v === undefined).length,

    /* ---- 逻辑与容错 ---- */
    IFERROR: (a) => (isError(a[0]) ? a[1] : a[0]),
    IFNA: (a) => (a[0] === ERR.VALUE || a[0] === ERR.NAME ? a[1] : a[0]),

    /* ---- 文本处理 ---- */
    LEFT: (a) => {
      const n = a.length > 1 ? toNumber(a[1]) : 1;
      return toStringValue(a[0]).slice(0, Math.max(0, n));
    },
    RIGHT: (a) => {
      const n = a.length > 1 ? toNumber(a[1]) : 1;
      const s = toStringValue(a[0]);
      return n <= 0 ? '' : s.slice(-Math.floor(n));
    },
    MID: (a) => {
      const s = toStringValue(a[0]);
      const start = Math.max(0, toNumber(a[1]) - 1);
      const len = Math.max(0, toNumber(a[2]));
      return s.substr(start, len);
    },
    FIND: (a) => {
      const pos = toStringValue(a[1]).indexOf(toStringValue(a[0]));
      return pos < 0 ? ERR.VALUE : pos + 1;
    },
    SUBSTITUTE: (a) => toStringValue(a[0]).split(toStringValue(a[1])).join(toStringValue(a[2])),
    REPT: (a) => {
      const n = Math.max(0, Math.floor(toNumber(a[1])));
      return n > 1000 ? ERR.VALUE : toStringValue(a[0]).repeat(n);
    },

    /* ---- 数学 ---- */
    CEILING: (a) => Math.ceil(toNumber(a[0])),
    FLOOR: (a) => Math.floor(toNumber(a[0])),
    SIGN: (a) => Math.sign(toNumber(a[0])),
    EXP: (a) => Math.exp(toNumber(a[0])),
    LN: (a) => {
      const n = toNumber(a[0]);
      return n <= 0 ? ERR.NUM : Math.log(n);
    },
    LOG10: (a) => {
      const n = toNumber(a[0]);
      return n <= 0 ? ERR.NUM : Math.log10(n);
    },

    /* ---- 日期与时间 ---- */
    TODAY: () => formatDate(new Date()),
    NOW: () => formatDate(new Date()) + ' ' + formatTime(new Date()),
    YEAR: (a) => new Date(toDate(a[0])).getFullYear(),
    MONTH: (a) => new Date(toDate(a[0])).getMonth() + 1,
    DAY: (a) => new Date(toDate(a[0])).getDate(),

    /* ---- 查找与引用 ---- */
    VLOOKUP: (a) => lookupInRows(a, 0),
    HLOOKUP: (a) => lookupInRows(a, 1)
  };

  /** 条件匹配：支持数字、文本与 > < >= <= <> 前缀 */
  function matchCriterion(value, criterion) {
    const c = String(criterion);
    const m = /^(>=|<=|<>|>|<|=)?(.*)$/.exec(c);
    const op = m[1] || '=';
    const target = m[2];
    const bothNum = value !== '' && !isNaN(toNumber(value)) && target !== '' && !isNaN(Number(target));
    if (bothNum) {
      const v = toNumber(value), t = Number(target);
      if (op === '>') return v > t;
      if (op === '<') return v < t;
      if (op === '>=') return v >= t;
      if (op === '<=') return v <= t;
      if (op === '<>') return v !== t;
      return v === t;
    }
    const vs = toStringValue(value);
    if (op === '>') return vs > target;
    if (op === '<') return vs < target;
    if (op === '>=') return vs >= target;
    if (op === '<=') return vs <= target;
    if (op === '<>') return vs !== target;
    return vs === target;
  }

  function formatDate(d) {
    return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') +
      '-' + String(d.getDate()).padStart(2, '0');
  }

  function formatTime(d) {
    return String(d.getHours()).padStart(2, '0') + ':' +
      String(d.getMinutes()).padStart(2, '0') + ':' +
      String(d.getSeconds()).padStart(2, '0');
  }

  function toDate(v) {
    if (v instanceof Date) return v.getTime();
    if (typeof v === 'number') return v;
    const n = Date.parse(toStringValue(v));
    return isNaN(n) ? 0 : n;
  }

  /**
   * VLOOKUP / HLOOKUP 的共用实现。
   * a = [查找值, 区域二维数组, 返回序号(1 基), 是否近似匹配]
   */
  function lookupInRows(a, axis) {
    const table = a[1];
    if (!Array.isArray(table) || !Array.isArray(table[0])) return ERR.REF;
    const index = Math.floor(toNumber(a[2])) - 1;
    if (index < 0) return ERR.VALUE;
    const approx = a.length > 3 ? isTrue(a[3]) : false;
    const key = toStringValue(a[0]);

    if (axis === 0) {
      for (let r = 0; r < table.length; r++) {
        const cell = table[r][0];
        if (approx) {
          if (toNumber(cell) <= toNumber(key)) {
            const row = table[r];
            return index < row.length ? row[index] : ERR.REF;
          }
        } else if (toStringValue(cell) === key) {
          return index < table[r].length ? table[r][index] : ERR.REF;
        }
      }
    } else {
      const head = table[0];
      for (let c = 0; c < head.length; c++) {
        if (toStringValue(head[c]) === key) {
          return index < table.length ? table[index][c] : ERR.REF;
        }
      }
    }
    return ERR.NA || '#N/A';
  }

  function callFunction(name, args) {
    const fn = FUNCTIONS[name];
    if (!fn) return ERR.NAME;
    try {
      const result = fn(args);
      return result === undefined ? ERR.VALUE : result;
    } catch (err) {
      return ERR.ERROR;
    }
  }

  /* ---------------------------------------------------------------- */
  /* 求值                                                              */
  /* ---------------------------------------------------------------- */

  /**
   * 计算单个单元格的值。
   * @param {Workbook} workbook 工作簿
   * @param {Sheet} sheet 所在工作表
   * @param {number} row 行索引（0 基）
   * @param {number} col 列索引（0 基）
   * @param {Set} stack 当前调用栈，用于循环引用检测
   */
  function evaluateCell(workbook, sheet, row, col, stack) {
    const M = global.SheetModel;
    const key = sheet.name + '!' + M.addr(row, col);
    const cell = sheet.cell(row, col, false);
    if (!cell || cell.v === '' || cell.v === null || cell.v === undefined) return '';

    let raw = cell.v;

    // 以单引号开头表示强制作为文本
    if (typeof raw === 'string' && raw.charAt(0) === "'") return raw.slice(1);

    // 非公式：数字类型直接返回，字符串交给 toNumber 在运算时转换
    if (typeof raw !== 'string' || raw.charAt(0) !== '=') return raw;

    if (stack.has(key)) return ERR.CIRC;
    stack.add(key);

    try {
      const expr = raw.slice(1);
      const tokens = tokenize(expr);
      const ctx = {
        letterToCol: M.letterToCol,
        getCell: (sheetName, r, c) => {
          let target = sheet;
          if (sheetName) {
            target = workbook.sheets.find(s => s.name.toLowerCase() === sheetName.toLowerCase());
            if (!target) return ERR.REF;
          }
          return evaluateCell(workbook, target, r, c, stack);
        },
        getRange: (sheetName, r1, c1, r2, c2) => {
          let target = sheet;
          if (sheetName) {
            target = workbook.sheets.find(s => s.name.toLowerCase() === sheetName.toLowerCase());
            if (!target) return ERR.REF;
          }
          const values = [];
          for (let r = r1; r <= r2; r++) {
            const rowValues = [];
            for (let c = c1; c <= c2; c++) {
              rowValues.push(evaluateCell(workbook, target, r, c, stack));
            }
            values.push(rowValues);
          }
          return values;
        }
      };
      const parser = new Parser(tokens, ctx);
      return parser.parse();
    } catch (err) {
      return ERR.ERROR;
    } finally {
      stack.delete(key);
    }
  }

  /**
   * 重算整张工作簿。
   * @returns {Object} { "Sheet1!A1": 计算后的值 }
   */
  function evaluateAll(workbook) {
    const result = {};
    workbook.sheets.forEach(sheet => {
      Object.keys(sheet.cells).forEach(address => {
        const pos = global.SheetModel.parseAddr(address);
        if (!pos) return;
        result[sheet.name + '!' + address] = evaluateCell(workbook, sheet, pos.row, pos.col, new Set());
      });
    });
    return result;
  }

  /** 给状态栏用的聚合统计 */
  function summarize(values) {
    const nums = numericValues(values);
    return {
      count: numericValues(values).length,
      countAll: values.filter(v => v !== '' && v !== null && v !== undefined).length,
      sum: nums.reduce((a, b) => a + b, 0),
      average: nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : 0
    };
  }

  /** 函数清单（供“函数向导”面板展示，全部为内置实现，不依赖外部服务） */
  const FUNCTION_META = [
    { name: 'SUM', category: '数学统计', usage: 'SUM(数值1, 数值2, …)', desc: '求和' },
    { name: 'AVERAGE', category: '数学统计', usage: 'AVERAGE(区域)', desc: '计算平均值' },
    { name: 'COUNT', category: '数学统计', usage: 'COUNT(区域)', desc: '统计数字个数' },
    { name: 'COUNTA', category: '数学统计', usage: 'COUNTA(区域)', desc: '统计非空单元格' },
    { name: 'COUNTIF', category: '数学统计', usage: 'COUNTIF(区域, 条件)', desc: '按条件计数' },
    { name: 'SUMIF', category: '数学统计', usage: 'SUMIF(区域, 条件, 求和区域)', desc: '按条件求和' },
    { name: 'MAX', category: '数学统计', usage: 'MAX(区域)', desc: '最大值' },
    { name: 'MIN', category: '数学统计', usage: 'MIN(区域)', desc: '最小值' },
    { name: 'MEDIAN', category: '数学统计', usage: 'MEDIAN(区域)', desc: '中位数' },
    { name: 'ROUND', category: '数学统计', usage: 'ROUND(数值, 位数)', desc: '四舍五入' },
    { name: 'ABS', category: '数学统计', usage: 'ABS(数值)', desc: '绝对值' },
    { name: 'MOD', category: '数学统计', usage: 'MOD(被除数, 除数)', desc: '求余数' },
    { name: 'SUMPRODUCT', category: '数学统计', usage: 'SUMPRODUCT(区域1, 区域2)', desc: '对应相乘后求和' },
    { name: 'IF', category: '逻辑判断', usage: 'IF(条件, 真值, 假值)', desc: '条件判断' },
    { name: 'IFERROR', category: '逻辑判断', usage: 'IFERROR(公式, 出错值)', desc: '公式出错时返回指定值' },
    { name: 'AND', category: '逻辑判断', usage: 'AND(条件1, 条件2)', desc: '所有条件为真' },
    { name: 'OR', category: '逻辑判断', usage: 'OR(条件1, 条件2)', desc: '任一条件为真' },
    { name: 'NOT', category: '逻辑判断', usage: 'NOT(条件)', desc: '取反' },
    { name: 'LEFT', category: '文本处理', usage: 'LEFT(文本, 个数)', desc: '取左侧字符' },
    { name: 'RIGHT', category: '文本处理', usage: 'RIGHT(文本, 个数)', desc: '取右侧字符' },
    { name: 'MID', category: '文本处理', usage: 'MID(文本, 起始, 个数)', desc: '截取中间字符' },
    { name: 'LEN', category: '文本处理', usage: 'LEN(文本)', desc: '文本长度' },
    { name: 'FIND', category: '文本处理', usage: 'FIND(查找文本, 原文本)', desc: '查找位置' },
    { name: 'SUBSTITUTE', category: '文本处理', usage: 'SUBSTITUTE(文本, 旧, 新)', desc: '替换文本' },
    { name: 'CONCAT', category: '文本处理', usage: 'CONCAT(文本1, 文本2)', desc: '连接文本' },
    { name: 'TODAY', category: '日期时间', usage: 'TODAY()', desc: '当前日期' },
    { name: 'NOW', category: '日期时间', usage: 'NOW()', desc: '当前日期时间' },
    { name: 'YEAR', category: '日期时间', usage: 'YEAR(日期)', desc: '取年份' },
    { name: 'MONTH', category: '日期时间', usage: 'MONTH(日期)', desc: '取月份' },
    { name: 'DAY', category: '日期时间', usage: 'DAY(日期)', desc: '取日期中的日' },
    { name: 'VLOOKUP', category: '查找引用', usage: 'VLOOKUP(值, 区域, 列号)', desc: '纵向查找' },
    { name: 'HLOOKUP', category: '查找引用', usage: 'HLOOKUP(值, 区域, 行号)', desc: '横向查找' }
  ];

  global.FormulaEngine = {
    evaluateAll,
    evaluateCell,
    summarize,
    isError,
    ERR,
    functionList: FUNCTION_META,
    // 以下导出便于单独测试与扩展自定义函数
    tokenize,
    registerFunction(name, fn) {
      FUNCTIONS[String(name).toUpperCase()] = fn;
    }
  };

})(window);
