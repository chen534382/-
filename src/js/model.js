/**
 * model.js —— 表格数据模型
 * ------------------------------------------------------------
 * 纯数据结构，不依赖任何 UI。所有单元格数据都保存在内存中，
 * 需要持久化时由 storage.js / fileio.js 序列化到本机磁盘。
 *
 * 数据结构说明：
 *   Workbook
 *     └─ sheets: Sheet[]
 *          └─ cells: { "A1": { v: 原始值, s: 样式对象 } }
 *
 *   v（value）：用户输入的内容。公式以 "=" 开头，例如 "=SUM(A1:A5)"
 *   s（style）：字体、颜色、对齐、边框、数字格式等
 */

(function (global) {
  'use strict';

  /** 默认单元格样式 */
  function defaultStyle() {
    return {
      font: 'Microsoft YaHei',
      size: 11,
      bold: false,
      italic: false,
      underline: false,
      color: '#1f2733',
      bg: '#ffffff',
      align: 'left',      // left / center / right
      valign: 'middle',   // top / middle / bottom
      border: false,      // 是否显示单元格边框
      borderWidth: 'thin',// 边框线型：thin / medium / thick
      fmt: 'general',     // general / number / percent / currency
      decimals: null      // 小数位数：null 跟随数字格式默认，0~8 为固定位数
    };
  }

  /** 边框线型白名单 */
  const BORDER_WIDTHS = ['thin', 'medium', 'thick'];

  /** 规范化小数位数：null 表示跟随格式默认 */
  function normalizeDecimals(value) {
    if (value === null || value === undefined || value === '' || value === 'auto') return null;
    const n = Number(value);
    if (isNaN(n)) return null;
    return Math.max(0, Math.min(8, Math.round(n)));
  }

  /**
   * 统一的单元格显示文本：网格、打印、导出共用。
   * decimals 为数字时覆盖数字格式默认的两位小数；percent 按百分比显示。
   */
  function formatDisplay(value, style) {
    if (value === null || value === undefined || value === '') return '';
    if (global.FormulaEngine && global.FormulaEngine.isError(value)) return String(value);
    const s = style || defaultStyle();
    const fmt = s.fmt || 'general';
    const dec = normalizeDecimals(s.decimals);
    if (fmt === 'general' && dec === null) return String(value);
    const n = Number(value);
    if (isNaN(n) || value === '') return String(value);
    const digits = dec === null ? 2 : dec;
    if (fmt === 'percent') return (n * 100).toFixed(digits) + '%';
    if (fmt === 'currency') {
      return '¥' + n.toLocaleString('zh-CN', {
        minimumFractionDigits: digits,
        maximumFractionDigits: digits
      });
    }
    return n.toFixed(digits);
  }

  /**
   * 简易工作表保护口令摘要（仅防误改，不是高强度加密）。
   * 与登录密码锁相互独立：这里只限制当前工作表的编辑。
   */
  function protectHash(text) {
    const s = String(text || '');
    let h1 = 5381, h2 = 52711;
    for (let i = 0; i < s.length; i++) {
      const code = s.charCodeAt(i);
      h1 = ((h1 << 5) + h1 + code) | 0;
      h2 = ((h2 << 5) + h2 + code) | 0;
    }
    return ('00000000' + (h1 >>> 0).toString(16)).slice(-8) +
           ('00000000' + (h2 >>> 0).toString(16)).slice(-8);
  }

  /** 创建一个空单元格 */
  function createCell(value, style) {
    return {
      v: value === undefined || value === null ? '' : value,
      s: style ? Object.assign(defaultStyle(), style) : defaultStyle()
    };
  }

  /** 列序号 -> 列字母：0 -> A, 25 -> Z, 26 -> AA */
  function colToLetter(col) {
    let n = col + 1, s = '';
    while (n > 0) {
      const rem = (n - 1) % 26;
      s = String.fromCharCode(65 + rem) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  /** 列字母 -> 列序号：A -> 0, AA -> 26 */
  function letterToCol(letters) {
    let n = 0;
    const s = String(letters).toUpperCase();
    for (let i = 0; i < s.length; i++) {
      n = n * 26 + (s.charCodeAt(i) - 64);
    }
    return n - 1;
  }

  /** 行列索引 -> 地址字符串 */
  function addr(row, col) {
    return colToLetter(col) + (row + 1);
  }

  /** 地址字符串 -> { row, col }（0 基） */
  function parseAddr(str) {
    const m = /^\$?([A-Za-z]+)\$?(\d+)$/.exec(String(str).trim());
    if (!m) return null;
    return { col: letterToCol(m[1]), row: parseInt(m[2], 10) - 1 };
  }

  /** 规范化选区，保证 r1<=r2、c1<=c2 */
  function normalizeRange(r1, c1, r2, c2) {
    return {
      r1: Math.min(r1, r2),
      c1: Math.min(c1, c2),
      r2: Math.max(r1, r2),
      c2: Math.max(c1, c2)
    };
  }

  /* ---------------------------------------------------------------- */
  /* Sheet                                                            */
  /* ---------------------------------------------------------------- */

  class Sheet {
    constructor(name) {
      this.name = name || 'Sheet1';
      this.cells = {};          // 地址 -> Cell
      this.rowCount = 100;      // 可见行数（可按需增加）
      this.colCount = 26;       // 可见列数（可按需增加）
      this.colWidths = {};      // 列索引 -> 像素宽度
      this.rowHeights = {};     // 行索引 -> 像素高度
      this.hiddenRows = [];     // 被筛选隐藏的行索引
      this.filter = null;       // 当前筛选状态
      this.merges = [];         // 合并区域 [{ r1, c1, r2, c2 }]（0 基，含端点）
      this.protected = false;   // 工作表保护开关
      this.passwordHash = '';   // 保护口令摘要（简易校验）
      this.unlockedCells = {};  // 显式允许编辑的单元格地址集合
    }

    /** 启用工作表保护 */
    setProtection(password) {
      this.protected = true;
      this.passwordHash = protectHash(password);
    }

    /** 校验保护口令 */
    checkProtection(password) {
      return this.protected && this.passwordHash === protectHash(password);
    }

    /** 解除工作表保护 */
    clearProtection(password) {
      if (!this.checkProtection(password)) return false;
      this.protected = false;
      this.passwordHash = '';
      return true;
    }

    /** 受保护时，未显式解锁的单元格不可编辑 */
    isLocked(row, col) {
      return !!this.protected && !this.unlockedCells[addr(row, col)];
    }

    /** 设置单元格的“受保护时仍可编辑”标记 */
    setCellUnlocked(row, col, unlocked) {
      const key = addr(row, col);
      if (unlocked) this.unlockedCells[key] = true;
      else delete this.unlockedCells[key];
    }

    /** 获取单元格，不存在时可选创建 */
    cell(row, col, create) {
      const key = addr(row, col);
      if (!this.cells[key] && create) this.cells[key] = createCell();
      return this.cells[key] || null;
    }

    /** 设置单元格原始值 */
    setValue(row, col, value) {
      const c = this.cell(row, col, true);
      c.v = value === undefined || value === null ? '' : value;
      return c;
    }

    /** 获取原始值 */
    getValue(row, col) {
      const c = this.cell(row, col, false);
      return c ? c.v : '';
    }

    /* ---------- 合并 / 拆分 ---------- */

    /** 返回覆盖指定单元格的合并区域，没有则 null */
    mergeAt(row, col) {
      for (let i = 0; i < this.merges.length; i++) {
        const m = this.merges[i];
        if (row >= m.r1 && row <= m.r2 && col >= m.c1 && col <= m.c2) return m;
      }
      return null;
    }

    /** 该单元格是否被合并区覆盖（非左上角，渲染时跳过） */
    isMergeCovered(row, col) {
      const m = this.mergeAt(row, col);
      return !!m && !(row === m.r1 && col === m.c1);
    }

    /** 返回可编辑的锚点坐标：合并区内的单元格统一指向左上角 */
    mergeAnchor(row, col) {
      const m = this.mergeAt(row, col);
      return m ? { r: m.r1, c: m.c1 } : { r: row, c: col };
    }

    /**
     * 合并选区：移除与选区相交的旧合并，仅保留左上角的值，其余单元格值清空。
     * 返回新合并区域；单格选区返回 null。
     */
    mergeCells(range) {
      const r = normalizeRange(range.r1, range.c1, range.r2, range.c2);
      if (r.r1 === r.r2 && r.c1 === r.c2) return null;
      const overlaps = m => !(m.r1 <= r.r2 && m.r2 >= r.r1 && m.c1 <= r.c2 && m.c2 >= r.c1);
      this.merges = this.merges.filter(overlaps);
      for (let row = r.r1; row <= r.r2; row++) {
        for (let col = r.c1; col <= r.c2; col++) {
          if (row !== r.r1 || col !== r.c1) this.setValue(row, col, '');
        }
      }
      this.merges.push(r);
      return r;
    }

    /** 拆分包含指定单元格的合并区，返回被拆分的区域 */
    unmergeAt(row, col) {
      const index = this.merges.findIndex(m =>
        row >= m.r1 && row <= m.r2 && col >= m.c1 && col <= m.c2);
      if (index < 0) return null;
      return this.merges.splice(index, 1)[0];
    }

    /** 给选区批量打补丁样式 */
    patchStyle(range, patch) {
      for (let r = range.r1; r <= range.r2; r++) {
        for (let c = range.c1; c <= range.c2; c++) {
          const cell = this.cell(r, c, true);
          Object.assign(cell.s, patch);
        }
      }
    }

    /** 清空选区内容（保留样式） */
    clearValues(range) {
      for (let r = range.r1; r <= range.r2; r++) {
        for (let c = range.c1; c <= range.c2; c++) {
          const cell = this.cell(r, c, false);
          if (cell) cell.v = '';
        }
      }
    }

    /** 删除选区（内容与样式一起移除） */
    deleteCells(range) {
      for (let r = range.r1; r <= range.r2; r++) {
        for (let c = range.c1; c <= range.c2; c++) {
          delete this.cells[addr(r, c)];
        }
      }
    }

    /** 插入一行（在 row 之前） */
    insertRow(row) {
      if (row < 0 || row > this.rowCount) return;
      const next = {};
      Object.keys(this.cells).forEach(key => {
        const p = parseAddr(key);
        let r = p.row;
        if (r >= row) r += 1;
        next[addr(r, p.col)] = this.cells[key];
      });
      this.cells = next;
      this.rowCount += 1;
      this.hiddenRows = this.hiddenRows.map(x => x >= row ? x + 1 : x);
      // 跨越插入行的合并区直接拆分，整体在下方的合并区顺势下移
      this.merges = this.merges
        .filter(m => !(row > m.r1 && row <= m.r2))
        .map(m => m.r1 >= row
          ? { r1: m.r1 + 1, r2: m.r2 + 1, c1: m.c1, c2: m.c2 }
          : m);
    }

    /** 删除一行 */
    deleteRow(row) {
      if (row < 0 || row >= this.rowCount) return;
      const next = {};
      Object.keys(this.cells).forEach(key => {
        const p = parseAddr(key);
        if (p.row === row) return;
        const r = p.row > row ? p.row - 1 : p.row;
        next[addr(r, p.col)] = this.cells[key];
      });
      this.cells = next;
      this.rowCount = Math.max(1, this.rowCount - 1);
      this.hiddenRows = this.hiddenRows.filter(x => x !== row).map(x => x > row ? x - 1 : x);
      this.merges = this.merges
        .filter(m => !(m.r1 <= row && row <= m.r2))
        .map(m => m.r1 > row
          ? { r1: m.r1 - 1, r2: m.r2 - 1, c1: m.c1, c2: m.c2 }
          : m);
    }

    /** 插入一列（在 col 之前） */
    insertCol(col) {
      if (col < 0 || col > this.colCount) return;
      const next = {};
      Object.keys(this.cells).forEach(key => {
        const p = parseAddr(key);
        let c = p.col;
        if (c >= col) c += 1;
        next[addr(p.row, c)] = this.cells[key];
      });
      this.cells = next;
      this.colCount += 1;
      this.merges = this.merges
        .filter(m => !(col > m.c1 && col <= m.c2))
        .map(m => m.c1 >= col
          ? { r1: m.r1, r2: m.r2, c1: m.c1 + 1, c2: m.c2 + 1 }
          : m);
    }

    /** 删除一列 */
    deleteCol(col) {
      if (col < 0 || col >= this.colCount) return;
      const next = {};
      Object.keys(this.cells).forEach(key => {
        const p = parseAddr(key);
        if (p.col === col) return;
        const c = p.col > col ? p.col - 1 : p.col;
        next[addr(p.row, c)] = this.cells[key];
      });
      this.cells = next;
      this.colCount = Math.max(1, this.colCount - 1);
      this.merges = this.merges
        .filter(m => !(m.c1 <= col && col <= m.c2))
        .map(m => m.c1 > col
          ? { r1: m.r1, r2: m.r2, c1: m.c1 - 1, c2: m.c2 - 1 }
          : m);
    }

    /** 计算已有数据的范围，用于“全选数据区域 / 自动筛选” */
    dataRange() {
      let maxR = -1, maxC = -1;
      Object.keys(this.cells).forEach(key => {
        const c = this.cells[key];
        if (!c || c.v === '' || c.v === null || c.v === undefined) return;
        const p = parseAddr(key);
        if (!p) return;
        if (p.row > maxR) maxR = p.row;
        if (p.col > maxC) maxC = p.col;
      });
      if (maxR < 0) return { r1: 0, c1: 0, r2: 0, c2: 0 };
      return { r1: 0, c1: 0, r2: maxR, c2: maxC };
    }
  }

  /* ---------------------------------------------------------------- */
  /* Workbook                                                          */
  /* ---------------------------------------------------------------- */

  class Workbook {
    constructor() {
      this.name = '未命名工作簿';
      this.sheets = [new Sheet('Sheet1')];
      this.active = 0;
      this.filePath = '';   // 上次保存的本地路径
    }

    get activeSheet() {
      return this.sheets[this.active] || this.sheets[0];
    }

    addSheet(name) {
      let base = name || 'Sheet';
      let n = this.sheets.length + 1;
      let final = base + n;
      let i = n;
      while (this.sheets.some(s => s.name.toLowerCase() === final.toLowerCase())) {
        i += 1;
        final = base + i;
      }
      this.sheets.push(new Sheet(final));
      this.active = this.sheets.length - 1;
      return this.sheets[this.active];
    }

    removeSheet(index) {
      if (this.sheets.length <= 1) return false;
      this.sheets.splice(index, 1);
      this.active = Math.min(this.active, this.sheets.length - 1);
      return true;
    }

    renameSheet(index, name) {
      const clean = String(name || '').trim().replace(/[\\/?*\[\]:]/g, '_');
      if (!clean) return false;
      if (this.sheets.some((s, i) => i !== index && s.name.toLowerCase() === clean.toLowerCase())) {
        return false;
      }
      this.sheets[index].name = clean;
      return true;
    }

    /** 序列化为普通 JSON（用于本地自动保存） */
    toJSON() {
      return {
        name: this.name,
        active: this.active,
        filePath: this.filePath,
        sheets: this.sheets.map(s => ({
          name: s.name,
          cells: s.cells,
          rowCount: s.rowCount,
          colCount: s.colCount,
          colWidths: s.colWidths,
          rowHeights: s.rowHeights,
          hiddenRows: s.hiddenRows,
          filter: s.filter,
          merges: s.merges,
          protected: s.protected,
          passwordHash: s.passwordHash,
          unlockedCells: s.unlockedCells
        }))
      };
    }

    /** 从 JSON 恢复（容错处理，避免本地文件损坏导致白屏） */
    static fromJSON(data) {
      const wb = new Workbook();
      if (!data || !Array.isArray(data.sheets) || data.sheets.length === 0) return wb;
      wb.name = data.name || wb.name;
      wb.filePath = data.filePath || '';
      wb.sheets = data.sheets.map(raw => {
        const s = new Sheet(raw.name || 'Sheet');
        s.cells = raw.cells && typeof raw.cells === 'object' ? raw.cells : {};
        // 兼容旧版本自动保存文件：补齐新增的样式字段
        Object.keys(s.cells).forEach(key => {
          const cell = s.cells[key];
          if (cell && typeof cell === 'object') {
            cell.s = Object.assign(defaultStyle(), cell.s || {});
          }
        });
        s.rowCount = Math.max(10, Number(raw.rowCount) || 100);
        s.colCount = Math.max(5, Number(raw.colCount) || 26);
        s.colWidths = raw.colWidths || {};
        s.rowHeights = raw.rowHeights || {};
        s.hiddenRows = Array.isArray(raw.hiddenRows) ? raw.hiddenRows : [];
        s.filter = raw.filter || null;
        s.merges = Array.isArray(raw.merges)
          ? raw.merges
            .filter(m => m && ['r1', 'c1', 'r2', 'c2'].every(k => Number.isFinite(Number(m[k]))))
            .map(m => normalizeRange(Number(m.r1), Number(m.c1), Number(m.r2), Number(m.c2)))
            .filter(m => m.r1 !== m.r2 || m.c1 !== m.c2)
          : [];
        s.protected = !!raw.protected;
        s.passwordHash = raw.passwordHash || '';
        s.unlockedCells = raw.unlockedCells && typeof raw.unlockedCells === 'object' ? raw.unlockedCells : {};
        return s;
      });
      wb.active = Math.max(0, Math.min(Number(data.active) || 0, wb.sheets.length - 1));
      return wb;
    }
  }

  /* ---------------------------------------------------------------- */
  /* 导出                                                              */
  /* ---------------------------------------------------------------- */
  global.SheetModel = {
    defaultStyle,
    createCell,
    formatDisplay,
    normalizeDecimals,
    BORDER_WIDTHS,
    colToLetter,
    letterToCol,
    addr,
    parseAddr,
    normalizeRange,
    protectHash,
    Sheet,
    Workbook
  };

})(window);
