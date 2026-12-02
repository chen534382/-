/**
 * app.js —— 应用主控
 * ------------------------------------------------------------
 * 把数据模型、公式引擎、网格、工具栏、文件 IO 串起来。
 * 所有操作都先记录在撤销栈中，再修改内存数据，最后重算 + 重绘。
 */

(function (global) {
  'use strict';

  const M = global.SheetModel;
  const FE = global.FormulaEngine;

  /* ---------------------------------------------------------------- */
  /* 全局状态                                                          */
  /* ---------------------------------------------------------------- */
  const state = {
    workbook: new M.Workbook(),
    evalMap: {},
    selection: { r1: 0, c1: 0, r2: 0, c2: 0 },
    anchor: { r: 0, c: 0 },
    activeCell: { r: 0, c: 0 },
    editingInput: null,
    clipboard: null,        // 内部剪贴板（保留样式）
    formatPainter: null,    // 格式刷：待应用的源样式矩阵
    undoStack: [],
    redoStack: [],
    dirty: false,
    unlocked: false,
    hasPassword: false,
    workspacePath: ''   // 默认工作区（当前文件夹），由主进程提供
  };

  const MAX_HISTORY = 60;

  /* ---------------------------------------------------------------- */
  /* 基础工具                                                          */
  /* ---------------------------------------------------------------- */

  function activeSheet() {
    return state.workbook.activeSheet;
  }

  /** 工作表保护检查：所有会修改单元格的操作都要先过这一关 */
  function canEdit() {
    return !global.ExtProtect || global.ExtProtect.guard();
  }

  /** 合并区内任意单元格的样式与内容都以左上角为准 */
  function activeAnchor() {
    return activeSheet().mergeAnchor(state.activeCell.r, state.activeCell.c);
  }

  function currentCell() {
    const sheet = activeSheet();
    const p = activeAnchor();
    return sheet.cell(p.r, p.c, false);
  }

  function deepClone(obj) {
    return obj ? JSON.parse(JSON.stringify(obj)) : null;
  }

  function pushUndo() {
    state.undoStack.push(JSON.stringify(state.workbook.toJSON()));
    if (state.undoStack.length > MAX_HISTORY) state.undoStack.shift();
    state.redoStack.length = 0;
  }

  function restoreSnapshot(snapshot) {
    state.workbook = M.Workbook.fromJSON(JSON.parse(snapshot));
    state.selection = { r1: 0, c1: 0, r2: 0, c2: 0 };
    state.activeCell = { r: 0, c: 0 };
    state.anchor = { r: 0, c: 0 };
    state.formatPainter = null;
    recompute();
    render();
    markDirty();
  }

  function markDirty() {
    state.dirty = true;
    document.getElementById('dirty-mark').classList.remove('hidden');
    if (global.api && global.api.setDirty) global.api.setDirty(true);
    scheduleAutosave();
  }

  function markClean() {
    state.dirty = false;
    document.getElementById('dirty-mark').classList.add('hidden');
    if (global.api && global.api.setDirty) global.api.setDirty(false);
  }

  const scheduleAutosave = global.Storage.debounce(() => {
    if (!state.unlocked) return;
    global.Storage.saveAutosave(state.workbook.toJSON()).then(ok => {
      if (ok) global.UI.setStatus('已自动保存到本机（' + new Date().toLocaleTimeString('zh-CN') + '）');
    });
  }, 900);

  function recompute() {
    state.evalMap = FE.evaluateAll(state.workbook);
    updateStats();
  }

  function updateStats() {
    const sheet = activeSheet();
    const values = [];
    const sel = state.selection;
    for (let r = sel.r1; r <= sel.r2; r++) {
      for (let c = sel.c1; c <= sel.c2; c++) {
        const raw = sheet.cell(r, c, false);
        if (!raw) continue;
        const key = sheet.name + '!' + M.addr(r, c);
        let v = raw.v;
        if (typeof v === 'string' && v.charAt(0) === '=') {
          v = state.evalMap[key] !== undefined ? state.evalMap[key] : '';
        }
        values.push(v);
      }
    }
    const s = FE.summarize(values);
    global.UI.setStats('计数 ' + s.count + ' / 非空 ' + s.countAll +
      '    求和 ' + formatNumber(s.sum) + '    平均 ' + formatNumber(s.average));
  }

  function formatNumber(n) {
    if (!isFinite(n)) return '0';
    return Math.round(n * 100) / 100;
  }

  function render() {
    global.Grid.render({
      workbook: state.workbook,
      evalMap: state.evalMap,
      selection: state.selection,
      activeCell: state.activeCell
    });
    global.UI.renderTabs(state.workbook, {
      onSwitch: switchSheet,
      onAdd: addSheet,
      onRename: renameSheet,
      onDelete: deleteSheet
    });
    global.UI.setToolbarState(styleState());
    updateFormulaBar();
    updateTitle();

    const sheet = activeSheet();
    document.getElementById('sheet-info').textContent =
      state.workbook.sheets.length + ' 个工作表 · ' + sheet.rowCount + ' 行 × ' + sheet.colCount + ' 列' +
      (sheet.protected ? ' · 已保护' : '');
  }

  function updateTitle() {
    const wb = state.workbook;
    const name = wb.name || (wb.filePath ? wb.filePath.split(/[\\/]/).pop() : '未命名工作簿');
    document.getElementById('file-name').textContent = name;
    document.getElementById('status-file').textContent = wb.filePath
      ? '本地文件：' + wb.filePath
      : '本地存储 · 不联网';
  }

  function styleState() {
    const cell = currentCell();
    const s = cell ? cell.s : M.defaultStyle();
    const sheet = activeSheet();
    return Object.assign({}, s, {
      filter: !!sheet.filter,
      painter: !!state.formatPainter,
      merged: !!sheet.mergeAt(state.activeCell.r, state.activeCell.c)
    });
  }

  function updateFormulaBar() {
    const input = document.getElementById('formula-input');
    const cell = currentCell();
    const p = activeAnchor();
    document.getElementById('name-box').textContent = M.addr(p.r, p.c);
    input.value = cell ? (cell.v === null || cell.v === undefined ? '' : String(cell.v)) : '';
    hideFormulaSuggest();
  }

  /* ---------------------------------------------------------------- */
  /* 公式输入预选                                                      */
  /* ---------------------------------------------------------------- */

  const COMMON_FORMULAS = ['SUM', 'AVERAGE', 'IF', 'COUNT', 'COUNTIF', 'SUMIF', 'MAX', 'MIN', 'ROUND', 'IFERROR'];
  let suggestItems = [];
  let suggestIndex = 0;

  function hideFormulaSuggest() {
    const box = document.getElementById('formula-suggest');
    if (box) {
      box.classList.add('hidden');
      box.innerHTML = '';
    }
    suggestItems = [];
    suggestIndex = 0;
  }

  function renderFormulaSuggest(list) {
    const box = document.getElementById('formula-suggest');
    if (!box) return;
    suggestItems = list;
    suggestIndex = 0;
    box.innerHTML = list.map((f, i) =>
      '<button type="button" class="fs-item' + (i === 0 ? ' active' : '') + '" data-index="' + i + '">' +
      '<b>' + f.name + '</b><span>' + (f.desc || '') + '</span></button>').join('') +
      '<div class="fs-tip">↑↓ 选择 · Enter / Tab 插入 · Esc 关闭</div>';
    if (!list.length) { hideFormulaSuggest(); return; }
    box.classList.remove('hidden');
    box.querySelectorAll('.fs-item').forEach(btn => {
      btn.addEventListener('mousedown', e => e.preventDefault());
      btn.addEventListener('click', () => acceptFormulaSuggest(Number(btn.dataset.index)));
    });
  }

  /** 根据输入内容生成候选函数；不处于 =函数名 状态时返回 null */
  function buildFormulaList(text) {
    if (!FE || !FE.functionList) return null;
    const match = /^=([A-Za-z]*)$/.exec(String(text || ''));
    if (!match) return null;
    const typed = match[1].toUpperCase();
    if (typed) {
      return FE.functionList.filter(f => f.name.indexOf(typed) === 0).slice(0, 8);
    }
    return COMMON_FORMULAS.map(name => FE.functionList.find(f => f.name === name)).filter(Boolean);
  }

  function updateFormulaSuggest() {
    const input = document.getElementById('formula-input');
    if (!input) return;
    const list = buildFormulaList(input.value);
    if (!list) { hideFormulaSuggest(); return; }
    renderFormulaSuggest(list);
  }

  function acceptFormulaSuggest(index) {
    const item = suggestItems[index];
    if (!item) return;
    const input = document.getElementById('formula-input');
    input.value = '=' + item.name + '(';
    hideFormulaSuggest();
    input.focus();
    global.UI.setStatus('已插入函数 ' + item.name + '，继续输入参数后按 Enter');
  }

  /* --- 单元格内编辑时的函数预选（跟随输入框定位） --- */

  let cellSuggestItems = [];
  let cellSuggestIndex = 0;
  let cellSuggestTarget = null;

  function hideCellSuggest() {
    const box = document.getElementById('cell-suggest');
    if (box) {
      box.classList.add('hidden');
      box.innerHTML = '';
    }
    cellSuggestItems = [];
    cellSuggestIndex = 0;
    cellSuggestTarget = null;
  }

  function isCellSuggestOpen(input) {
    const box = document.getElementById('cell-suggest');
    return !!box && !box.classList.contains('hidden') &&
      cellSuggestTarget === input && cellSuggestItems.length > 0;
  }

  function renderCellSuggest(list, input) {
    const box = document.getElementById('cell-suggest');
    if (!box || !input) return;
    cellSuggestItems = list;
    cellSuggestIndex = 0;
    cellSuggestTarget = input;
    box.innerHTML = list.map((f, i) =>
      '<button type="button" class="fs-item' + (i === 0 ? ' active' : '') + '" data-index="' + i + '">' +
      '<b>' + f.name + '</b><span>' + (f.desc || '') + '</span></button>').join('') +
      '<div class="fs-tip">↑↓ 选择 · Enter / Tab 插入 · Esc 关闭</div>';

    if (!list.length) { hideCellSuggest(); return; }
    box.classList.remove('hidden');

    const rect = input.getBoundingClientRect();
    const width = Math.min(420, Math.max(rect.width, 280));
    let left = rect.left;
    if (left + width > window.innerWidth - 8) left = Math.max(8, window.innerWidth - width - 8);
    let top = rect.bottom + 2;
    const height = box.offsetHeight || 0;
    if (top + height > window.innerHeight - 8) top = Math.max(8, rect.top - height - 2);
    box.style.left = left + 'px';
    box.style.top = top + 'px';
    box.style.width = width + 'px';

    box.querySelectorAll('.fs-item').forEach(btn => {
      btn.addEventListener('mousedown', e => e.preventDefault());
      btn.addEventListener('click', () => acceptCellSuggest(Number(btn.dataset.index)));
    });
  }

  function updateCellSuggest(input) {
    if (!input) return;
    const list = buildFormulaList(input.value);
    if (!list) { hideCellSuggest(); return; }
    renderCellSuggest(list, input);
  }

  function acceptCellSuggest(index) {
    const item = cellSuggestItems[index];
    const input = cellSuggestTarget;
    if (!item || !input) return;
    input.value = '=' + item.name + '(';
    input.focus();
    try { input.setSelectionRange(input.value.length, input.value.length); } catch (err) { /* 忽略 */ }
    hideCellSuggest();
    global.UI.setStatus('已插入函数 ' + item.name + '，继续输入参数后按 Enter');
  }

  /* ---------------------------------------------------------------- */
  /* 选区与编辑                                                        */
  /* ---------------------------------------------------------------- */

  function clamp(value, max) {
    return Math.max(0, Math.min(value, max));
  }

  function setSelection(r1, c1, r2, c2, extend) {
    const sheet = activeSheet();
    if (!extend) state.anchor = { r: clamp(r1, sheet.rowCount - 1), c: clamp(c1, sheet.colCount - 1) };
    const targetR = clamp(r2, sheet.rowCount - 1);
    const targetC = clamp(c2, sheet.colCount - 1);
    state.selection = M.normalizeRange(state.anchor.r, state.anchor.c, targetR, targetC);
    state.activeCell = { r: state.anchor.r, c: state.anchor.c };
    render();
    global.Grid.scrollToCell(targetR, targetC);
  }

  function moveSelection(dr, dc, extend) {
    const sheet = activeSheet();
    const baseR = extend ? state.selection.r2 : state.activeCell.r;
    const baseC = extend ? state.selection.c2 : state.activeCell.c;
    const r = clamp(baseR + dr, sheet.rowCount - 1);
    const c = clamp(baseC + dc, sheet.colCount - 1);
    setSelection(state.anchor.r, state.anchor.c, r, c, extend);
    if (!extend) global.Grid.scrollToCell(r, c);
  }

  function selectAll() {
    const sheet = activeSheet();
    const range = sheet.dataRange();
    setSelection(range.r1, range.c1, range.r2, range.c2, false);
  }

  function startEdit(row, col, initialChar) {
    if (!canEdit()) return;
    if (state.editingInput) commitEdit(false);
    const anchor = activeSheet().mergeAnchor(row, col);
    row = anchor.r;
    col = anchor.c;
    const sheet = activeSheet();
    const cell = sheet.cell(row, col, false);
    let initial = cell ? (cell.v === null || cell.v === undefined ? '' : String(cell.v)) : '';
    if (initialChar !== undefined) initial = initialChar;
    state.activeCell = { r: row, c: col };
    state.anchor = { r: row, c: col };
    state.selection = { r1: row, c1: col, r2: row, c2: col };
    render();

    const input = global.Grid.beginEdit(row, col, initial);
    if (!input) return;
    state.editingInput = input;

    input.addEventListener('input', () => updateCellSuggest(input));
    input.addEventListener('keydown', e => {
      // 预选面板打开时接管方向键与回车 / Tab / Esc
      if (isCellSuggestOpen(input)) {
        if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
          e.preventDefault(); e.stopPropagation();
          cellSuggestIndex = (cellSuggestIndex + (e.key === 'ArrowDown' ? 1 : -1) + cellSuggestItems.length) % cellSuggestItems.length;
          const box = document.getElementById('cell-suggest');
          box.querySelectorAll('.fs-item').forEach((el, i) => el.classList.toggle('active', i === cellSuggestIndex));
          return;
        }
        if (e.key === 'Enter' || e.key === 'Tab') {
          e.preventDefault(); e.stopPropagation();
          acceptCellSuggest(cellSuggestIndex);
          return;
        }
        if (e.key === 'Escape') {
          e.preventDefault(); e.stopPropagation();
          hideCellSuggest();
          return;
        }
      }
      if (e.key === 'Enter') {
        e.preventDefault();
        commitEdit(true, 1, 0);
      } else if (e.key === 'Tab') {
        e.preventDefault();
        commitEdit(true, 0, 1);
      } else if (e.key === 'Escape') {
        e.preventDefault();
        cancelEdit();
      }
      e.stopPropagation();
    });
    input.addEventListener('blur', () => {
      hideCellSuggest();
      if (state.editingInput === input) commitEdit(false);
    });

    // 初始内容为 "=" 或以 "=函数名" 开头时立即给出候选
    if (input.value.charAt(0) === '=') updateCellSuggest(input);
  }

  function commitEdit(move, dr, dc) {
    hideCellSuggest();
    const input = state.editingInput;
    if (!input) return;
    if (!canEdit()) { state.editingInput = null; render(); return; }
    const { r, c } = activeAnchor();
    const value = input.value;
    state.editingInput = null;

    pushUndo();
    activeSheet().setValue(r, c, value);
    recompute();
    render();
    markDirty();
    global.UI.setStatus('已编辑 ' + M.addr(r, c));

    if (move) {
      moveSelection(dr || 0, dc || 0, false);
    }
  }

  function cancelEdit() {
    hideCellSuggest();
    state.editingInput = null;
    render();
  }

  /* ---------------------------------------------------------------- */
  /* 样式操作                                                          */
  /* ---------------------------------------------------------------- */

  function patchStyle(patch) {
    if (!canEdit()) return;
    pushUndo();
    activeSheet().patchStyle(state.selection, patch);
    recompute();
    render();
    markDirty();
  }

  function toggleStyle(key) {
    const cell = currentCell();
    const s = cell ? cell.s : M.defaultStyle();
    const patch = {};
    patch[key] = !s[key];
    patchStyle(patch);
  }

  const actions = {
    setFont: value => patchStyle({ font: value }),
    setSize: value => patchStyle({ size: Number(value) || 11 }),
    setColor: value => patchStyle({ color: value }),
    setBg: value => patchStyle({ bg: value }),
    toggleBold: () => toggleStyle('bold'),
    toggleItalic: () => toggleStyle('italic'),
    toggleUnderline: () => toggleStyle('underline'),
    toggleBorder: () => toggleStyle('border'),
    setAlign: value => patchStyle({ align: value }),
    setVAlign: value => patchStyle({ valign: value }),
    setFormat: value => patchStyle({ fmt: value }),
    /* 本轮新增 */
    startFormatPainter,
    mergeCells,
    unmergeCells,
    increaseDecimals,
    decreaseDecimals,
    setDecimals,
    chooseDecimals,
    setBorderWidth,
    resetStyle
  };

  /* ---------------------------------------------------------------- */
  /* 新增：小数位 / 边框线型 / 格式刷 / 合并拆分                        */
  /* ---------------------------------------------------------------- */

  /** 当前单元格实际生效的小数位数（未指定时按格式默认两位） */
  function currentDecimals() {
    const cell = currentCell();
    const d = cell ? M.normalizeDecimals(cell.s.decimals) : null;
    return d === null ? 2 : d;
  }

  /** 设置选区小数位：'auto' / null 恢复跟随格式默认 */
  function setDecimals(value) {
    const d = (value === 'auto' || value === '' || value === null || value === undefined)
      ? null : M.normalizeDecimals(value);
    patchStyle({ decimals: d });
    global.UI.setStatus(d === null
      ? '小数位已恢复为数字格式默认（两位）'
      : '已设置 ' + d + ' 位小数（可用“← 后退”撤销）');
  }

  function increaseDecimals() {
    const next = currentDecimals();
    if (next >= 8) { global.UI.setStatus('小数位最多 8 位'); return; }
    setDecimals(next + 1);
  }

  function decreaseDecimals() {
    const next = currentDecimals();
    if (next <= 0) { global.UI.setStatus('小数位最少 0 位'); return; }
    setDecimals(next - 1);
  }

  function chooseDecimals() {
    const cell = currentCell();
    const value = (cell && cell.s.decimals !== null && cell.s.decimals !== undefined)
      ? String(cell.s.decimals) : 'auto';
    global.UI.showModal({
      title: '指定小数位数',
      fields: [{
        key: 'decimals', label: '小数位数（0 ~ 8）', type: 'select',
        options: global.UI.DECIMAL_OPTIONS, value
      }],
      okText: '应用',
      note: '仅影响显示，不改变单元格里的实际数值；设置会应用到整个选区。',
      onOk: values => { setDecimals(values.decimals); return true; }
    });
  }

  /** 边框线型：none / thin / medium / thick */
  function setBorderWidth(value) {
    if (value === 'none') {
      patchStyle({ border: false });
      global.UI.setStatus('已清除选区边框');
      return;
    }
    const width = M.BORDER_WIDTHS.indexOf(value) >= 0 ? value : 'thin';
    patchStyle({ border: true, borderWidth: width });
    global.UI.setStatus('已设置' + ({ thin: '细线', medium: '中线', thick: '粗线' }[width]) + '边框');
  }

  function resetStyle() {
    if (!canEdit()) return;
    pushUndo();
    activeSheet().patchStyle(state.selection, M.defaultStyle());
    recompute();
    render();
    markDirty();
    global.UI.setStatus('已把选区格式恢复为默认');
  }

  /** 格式刷：复制源选区的样式矩阵，框选目标后松开鼠标即应用 */
  function startFormatPainter() {
    if (state.formatPainter) { cancelFormatPainter(); return; }
    if (!canEdit()) return;
    const sheet = activeSheet();
    const sel = state.selection;
    const data = [];
    for (let r = sel.r1; r <= sel.r2; r++) {
      const row = [];
      for (let c = sel.c1; c <= sel.c2; c++) {
        const cell = sheet.cell(r, c, false);
        row.push(deepClone(cell ? cell.s : M.defaultStyle()));
      }
      data.push(row);
    }
    state.formatPainter = { data };
    global.UI.setStatus('格式刷已开启：框选目标区域后松开鼠标即复制格式；再次点击或按 Esc 取消');
    render();
  }

  function applyFormatPainter() {
    const painter = state.formatPainter;
    if (!painter) return;
    state.formatPainter = null;
    if (!canEdit()) { render(); return; }
    const sheet = activeSheet();
    const sel = state.selection;
    const rows = painter.data.length;
    const cols = painter.data[0].length;
    pushUndo();
    for (let r = sel.r1; r <= sel.r2; r++) {
      for (let c = sel.c1; c <= sel.c2; c++) {
        const src = painter.data[(r - sel.r1) % rows][(c - sel.c1) % cols];
        sheet.cell(r, c, true).s = Object.assign(M.defaultStyle(), deepClone(src));
      }
    }
    recompute();
    render();
    markDirty();
    global.UI.setStatus('已用格式刷把格式复制到 ' +
      (sel.r2 - sel.r1 + 1) * (sel.c2 - sel.c1 + 1) + ' 个单元格（内容不变）');
  }

  function cancelFormatPainter() {
    if (!state.formatPainter) return;
    state.formatPainter = null;
    render();
    global.UI.setStatus('已取消格式刷');
  }

  /** 合并选区并居中：非左上角的值会被清空，可用后退撤销 */
  function mergeCells() {
    if (!canEdit()) return;
    const sel = state.selection;
    if (sel.r1 === sel.r2 && sel.c1 === sel.c2) {
      global.UI.setStatus('请先框选两个以上的单元格再合并');
      return;
    }
    pushUndo();
    const sheet = activeSheet();
    const merged = sheet.mergeCells(sel);
    if (!merged) { state.undoStack.pop(); return; }
    const anchor = sheet.cell(merged.r1, merged.c1, true);
    anchor.s.align = 'center';
    anchor.s.valign = 'middle';
    state.selection = { r1: merged.r1, c1: merged.c1, r2: merged.r1, c2: merged.c1 };
    state.activeCell = { r: merged.r1, c: merged.c1 };
    state.anchor = { r: merged.r1, c: merged.c1 };
    recompute();
    render();
    markDirty();
    global.UI.setStatus('已合并 ' + M.addr(merged.r1, merged.c1) + ':' +
      M.addr(merged.r2, merged.c2) + '（只保留左上角内容，可用“← 后退”撤销）');
  }

  /** 拆分当前单元格所在的合并区 */
  function unmergeCells() {
    if (!canEdit()) return;
    const sheet = activeSheet();
    const m = sheet.mergeAt(state.activeCell.r, state.activeCell.c);
    if (!m) { global.UI.setStatus('当前单元格不在合并区域内，无需拆分'); return; }
    pushUndo();
    sheet.unmergeAt(state.activeCell.r, state.activeCell.c);
    recompute();
    render();
    markDirty();
    global.UI.setStatus('已拆分 ' + M.addr(m.r1, m.c1) + ':' + M.addr(m.r2, m.c2));
  }

  /* ---------------------------------------------------------------- */
  /* 撤销 / 重做 / 剪贴板                                               */
  /* ---------------------------------------------------------------- */

  function undo() {
    if (!state.undoStack.length) { global.UI.setStatus('没有可撤销的操作'); return; }
    state.redoStack.push(JSON.stringify(state.workbook.toJSON()));
    restoreSnapshot(state.undoStack.pop());
    global.UI.setStatus('已撤销');
  }

  function redo() {
    if (!state.redoStack.length) { global.UI.setStatus('没有可重做的操作'); return; }
    state.undoStack.push(JSON.stringify(state.workbook.toJSON()));
    restoreSnapshot(state.redoStack.pop());
    global.UI.setStatus('已重做');
  }

  function selectionAsText() {
    const sheet = activeSheet();
    const sel = state.selection;
    const lines = [];
    for (let r = sel.r1; r <= sel.r2; r++) {
      const row = [];
      for (let c = sel.c1; c <= sel.c2; c++) {
        const cell = sheet.cell(r, c, false);
        let v = cell ? cell.v : '';
        if (typeof v === 'string' && v.charAt(0) === '=') {
          const key = sheet.name + '!' + M.addr(r, c);
          v = state.evalMap[key] !== undefined ? state.evalMap[key] : v;
        }
        const text = v === null || v === undefined ? '' : String(v);
        row.push(/[",\r\n]/.test(text) ? '"' + text.replace(/"/g, '""') + '"' : text);
      }
      lines.push(row.join('\t'));
    }
    return lines.join('\n');
  }

  function writeSystemClipboard(text) {
    const ta = document.createElement('textarea');
    ta.value = text;
    ta.style.position = 'fixed';
    ta.style.left = '-9999px';
    document.body.appendChild(ta);
    ta.select();
    try { document.execCommand('copy'); } catch (err) { /* 忽略 */ }
    ta.remove();
  }

  function copy(cutMode) {
    const sheet = activeSheet();
    const sel = state.selection;
    const data = [];
    for (let r = sel.r1; r <= sel.r2; r++) {
      const row = [];
      for (let c = sel.c1; c <= sel.c2; c++) {
        const cell = sheet.cell(r, c, false);
        row.push(cell ? deepClone({ v: cell.v, s: cell.s }) : M.createCell());
      }
      data.push(row);
    }
    state.clipboard = { data, r1: sel.r1, c1: sel.c1, r2: sel.r2, c2: sel.c2 };
    writeSystemClipboard(selectionAsText());
    global.UI.setStatus(cutMode ? '已剪切 ' + (sel.r2 - sel.r1 + 1) + ' 行' : '已复制 ' + (sel.r2 - sel.r1 + 1) + ' 行');
    if (cutMode) clear();
  }

  function parseTSV(text) {
    const rows = [];
    let row = [], field = '', inQuotes = false;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (inQuotes) {
        if (ch === '"') {
          if (text[i + 1] === '"') { field += '"'; i++; }
          else inQuotes = false;
        } else field += ch;
      } else if (ch === '"') {
        inQuotes = true;
      } else if (ch === '\t') {
        row.push(field); field = '';
      } else if (ch === '\n') {
        row.push(field); rows.push(row); row = []; field = '';
      } else if (ch === '\r') {
        // 忽略
      } else {
        field += ch;
      }
    }
    if (field !== '' || row.length) { row.push(field); rows.push(row); }
    return rows;
  }

  function pasteText(text) {
    if (!canEdit()) return;
    pushUndo();
    const sheet = activeSheet();
    const rows = parseTSV(text);
    const src = state.clipboard && state.clipboard.data.length ? state.clipboard.data : null;
    const startR = state.selection.r1;
    const startC = state.selection.c1;

    rows.forEach((row, ri) => {
      row.forEach((value, ci) => {
        const r = startR + ri, c = startC + ci;
        if (r >= sheet.rowCount || c >= sheet.colCount) return;
        const cell = sheet.cell(r, c, true);
        cell.v = value;
        if (src && src[ri] && src[ri][ci] && src[ri][ci].s) {
          cell.s = Object.assign({}, src[ri][ci].s);
        }
      });
    });

    state.selection = M.normalizeRange(startR, startC,
      Math.min(startR + rows.length - 1, sheet.rowCount - 1),
      Math.min(startC + Math.max.apply(null, rows.map(x => x.length)) - 1, sheet.colCount - 1));
    recompute();
    render();
    markDirty();
    global.UI.setStatus('已粘贴 ' + rows.length + ' 行');
  }

  function clear() {
    if (!canEdit()) return;
    pushUndo();
    activeSheet().clearValues(state.selection);
    recompute();
    render();
    markDirty();
  }

  /* ---------------------------------------------------------------- */
  /* 工作表操作                                                        */
  /* ---------------------------------------------------------------- */

  function switchSheet(index) {
    state.workbook.active = index;
    const sheet = activeSheet();
    state.selection = { r1: 0, c1: 0, r2: 0, c2: 0 };
    state.activeCell = { r: 0, c: 0 };
    state.anchor = { r: 0, c: 0 };
    // 若行数变化，收紧选区
    state.selection.r2 = Math.min(state.selection.r2, sheet.rowCount - 1);
    recompute();
    render();
    markDirty();
  }

  function addSheet() {
    pushUndo();
    state.workbook.addSheet();
    state.selection = { r1: 0, c1: 0, r2: 0, c2: 0 };
    state.activeCell = { r: 0, c: 0 };
    state.anchor = { r: 0, c: 0 };
    recompute();
    render();
    markDirty();
  }

  function renameSheet(index, oldName) {
    global.UI.showModal({
      title: '重命名工作表',
      fields: [{ key: 'name', label: '工作表名称', value: oldName, type: 'text' }],
      onOk: values => {
        if (!state.workbook.renameSheet(index, values.name)) {
          global.UI.setStatus('名称为空或已被占用');
          return false;
        }
        recompute();
        render();
        markDirty();
        return true;
      }
    });
  }

  function deleteSheet(index) {
    global.UI.confirm('删除工作表', '确定要删除工作表吗？此操作可以撤销。', () => {
      pushUndo();
      state.workbook.removeSheet(index);
      state.selection = { r1: 0, c1: 0, r2: 0, c2: 0 };
      state.activeCell = { r: 0, c: 0 };
      state.anchor = { r: 0, c: 0 };
      recompute();
      render();
      markDirty();
    });
  }

  /* ---------------------------------------------------------------- */
  /* 行列 / 排序 / 筛选                                                 */
  /* ---------------------------------------------------------------- */

  function insertRow() { if (!canEdit()) return; pushUndo(); activeSheet().insertRow(state.activeCell.r); recompute(); render(); markDirty(); }
  function deleteRow() { if (!canEdit()) return; pushUndo(); activeSheet().deleteRow(state.activeCell.r); recompute(); render(); markDirty(); }
  function insertCol() { if (!canEdit()) return; pushUndo(); activeSheet().insertCol(state.activeCell.c); recompute(); render(); markDirty(); }
  function deleteCol() { if (!canEdit()) return; pushUndo(); activeSheet().deleteCol(state.activeCell.c); recompute(); render(); markDirty(); }

  /** 本地比较器：数字按数值，文本按拼音/字典序 */
  function compareValues(a, b) {
    const na = Number(a), nb = Number(b);
    if (a !== '' && b !== '' && !isNaN(na) && !isNaN(nb)) return na - nb;
    return String(a).localeCompare(String(b), 'zh-CN');
  }

  function sortRows(ascending) {
    if (!canEdit()) return;
    const sheet = activeSheet();
    const sel = state.selection;
    let range, hasHeader;

    if (sel.r2 > sel.r1 || sel.c2 > sel.c1) {
      range = M.normalizeRange(sel.r1, sel.c1, sel.r2, sel.c2);
      hasHeader = false;   // 手动选区：全部参与排序
    } else {
      range = sheet.dataRange();
      hasHeader = range.r2 > range.r1;  // 自动识别：首行作为表头
    }

    let keyCol = state.activeCell.c;
    if (keyCol < range.c1 || keyCol > range.c2) keyCol = range.c1;
    const firstDataRow = hasHeader ? range.r1 + 1 : range.r1;
    if (firstDataRow > range.r2) return;

    pushUndo();

    const rowData = [];
    for (let r = firstDataRow; r <= range.r2; r++) {
      const cells = [];
      for (let c = range.c1; c <= range.c2; c++) {
        const cell = sheet.cell(r, c, false);
        cells.push(cell ? deepClone({ v: cell.v, s: cell.s }) : M.createCell());
      }
      let key = sheet.cell(r, keyCol, false);
      key = key ? key.v : '';
      if (typeof key === 'string' && key.charAt(0) === '=') {
        key = state.evalMap[sheet.name + '!' + M.addr(r, keyCol)] || '';
      }
      rowData.push({ key, cells });
    }

    rowData.sort((a, b) => {
      const cmp = compareValues(a.key, b.key);
      return ascending ? cmp : -cmp;
    });

    rowData.forEach((item, i) => {
      const r = firstDataRow + i;
      item.cells.forEach((cell, j) => {
        sheet.cells[M.addr(r, range.c1 + j)] = deepClone(cell);
      });
    });

    recompute();
    render();
    markDirty();
    global.UI.setStatus(ascending ? '已按当前列升序排序' : '已按当前列降序排序');
  }

  function toggleFilter() {
    if (!canEdit()) return;
    const sheet = activeSheet();
    if (sheet.filter) {
      pushUndo();
      sheet.filter = null;
      sheet.hiddenRows = [];
      recompute();
      render();
      markDirty();
      global.UI.setStatus('已关闭筛选');
      return;
    }
    pushUndo();
    const range = sheet.dataRange();
    sheet.filter = { range, allowed: {} };
    sheet.hiddenRows = [];
    recompute();
    render();
    markDirty();
    global.UI.setStatus('筛选已开启，点击表头右侧箭头设置条件');
  }

  function onFilterClick(col, button) {
    const sheet = activeSheet();
    if (!sheet.filter) return;
    const range = sheet.filter.range;
    const values = [];
    for (let r = range.r1 + 1; r <= range.r2; r++) {
      const raw = sheet.cell(r, col, false);
      let v = raw ? raw.v : '';
      if (typeof v === 'string' && v.charAt(0) === '=') {
        const key = sheet.name + '!' + M.addr(r, col);
        v = state.evalMap[key] !== undefined ? state.evalMap[key] : v;
      }
      const text = v === null || v === undefined ? '' : String(v);
      if (values.indexOf(text) < 0) values.push(text);
    }
    values.sort((a, b) => a.localeCompare(b, 'zh-CN'));

    const allowed = sheet.filter.allowed[col] === undefined ? null : sheet.filter.allowed[col];
    global.UI.showFilterPopup(col, values, allowed, button, selected => {
      pushUndo();
      sheet.filter.allowed[col] = selected;
      applyFilter();
      recompute();
      render();
      markDirty();
      global.UI.setStatus('筛选已应用');
    });
  }

  function applyFilter() {
    const sheet = activeSheet();
    const filter = sheet.filter;
    if (!filter) { sheet.hiddenRows = []; return; }
    const range = filter.range;
    const hidden = [];
    for (let r = range.r1 + 1; r <= range.r2; r++) {
      let visible = true;
      Object.keys(filter.allowed).forEach(key => {
        const c = Number(key);
        const allowed = filter.allowed[key];
        if (!Array.isArray(allowed)) return;
        const raw = sheet.cell(r, c, false);
        let v = raw ? raw.v : '';
        if (typeof v === 'string' && v.charAt(0) === '=') {
          v = state.evalMap[sheet.name + '!' + M.addr(r, c)] || '';
        }
        if (allowed.indexOf(String(v === '' || v === null || v === undefined ? '' : v)) < 0) visible = false;
      });
      if (!visible) hidden.push(r);
    }
    sheet.hiddenRows = hidden;
  }

  /* ---------------------------------------------------------------- */
  /* 文件操作                                                          */
  /* ---------------------------------------------------------------- */

  function loadWorkbook(wb, filePath) {
    state.workbook = wb;
    if (filePath) wb.filePath = filePath;
    state.selection = { r1: 0, c1: 0, r2: 0, c2: 0 };
    state.activeCell = { r: 0, c: 0 };
    state.anchor = { r: 0, c: 0 };
    state.undoStack.length = 0;
    state.redoStack.length = 0;
    recompute();
    render();
    markClean();
  }

  async function newFile() {
    if (state.dirty) {
      if (global.api) {
        const r = await global.api.messageBox({
          type: 'question',
          message: '当前工作簿有未保存的更改，是否继续新建？',
          buttons: ['取消', '继续新建'],
          defaultId: 0
        });
        if (r.response !== 1) return;
      } else if (!window.confirm('当前工作簿有未保存的更改，是否继续新建？')) {
        return;
      }
    }
    loadWorkbook(new M.Workbook());
    global.UI.setStatus('已新建工作簿');
  }

  function pickFile() {
    if (global.api) {
      return global.api.openDialog({
        title: '打开表格文件',
        properties: ['openFile'],
        filters: [
          { name: '表格文件', extensions: ['xlsx', 'xlsm', 'csv'] },
          { name: '所有文件', extensions: ['*'] }
        ]
      }).then(result => result && !result.canceled ? result.filePaths[0] : null);
    }
    // 浏览器预览模式下的降级方案
    return new Promise(resolve => {
      const input = document.getElementById('file-input');
      input.value = '';
      input.onchange = () => resolve(input.files[0] || null);
      input.click();
    });
  }

  async function openFile(filePath) {
    try {
      let wb;
      let pathUsed = filePath;
      if (!pathUsed) pathUsed = await pickFile();
      if (!pathUsed) return;

      if (typeof pathUsed === 'string') {
        wb = await global.FileIO.readPath(pathUsed);
      } else {
        const buffer = await pathUsed.arrayBuffer();
        wb = global.FileIO.readArrayBuffer(buffer, pathUsed.name);
      }

      loadWorkbook(wb, typeof pathUsed === 'string' ? pathUsed : pathUsed.name);

      // 记录最近文件
      const recent = await global.Storage.get('recentFiles', []);
      const filtered = recent.filter(x => x !== wb.filePath);
      filtered.unshift(wb.filePath);
      await global.Storage.set('recentFiles', filtered.slice(0, 10));

      global.UI.setStatus('已打开：' + wb.filePath);
    } catch (err) {
      global.UI.setStatus('打开失败：' + err.message);
      if (global.api) {
        await global.api.messageBox({ type: 'error', message: '打开文件失败：' + err.message });
      }
    }
  }

  async function chooseSavePath(defaultName, filters) {
    // 只有 xlsx 路径才能“原位覆盖”；csv 文件必须另选路径保存为 xlsx
    if (state.workbook.filePath && /\.xlsx$/i.test(state.workbook.filePath)) {
      return state.workbook.filePath;
    }
    if (global.api) {
      const result = await global.api.saveDialog({
        title: '保存表格',
        defaultPath: defaultName,
        filters: filters
      });
      return result && !result.canceled ? result.filePath : null;
    }
    return null;
  }

  async function saveFile() {
    try {
      const wb = state.workbook;
      const name = (wb.name || '工作簿') + '.xlsx';
      const filePath = await chooseSavePath(name, [
        { name: 'Excel 工作簿', extensions: ['xlsx'] }
      ]);
      if (!filePath) return;
      const buffer = global.FileIO.buildXLSX(wb, state.evalMap);
      const result = await global.FileIO.saveBuffer(filePath, buffer);
      if (!result || result.ok === false) throw new Error(result && result.error || '写入失败');
      wb.filePath = filePath;
      wb.name = filePath.split(/[\\/]/).pop().replace(/\.xlsx$/i, '');
      markClean();
      updateTitle();
      global.UI.setStatus('已保存：' + filePath);
    } catch (err) {
      global.UI.setStatus('保存失败：' + err.message);
      if (global.api) await global.api.messageBox({ type: 'error', message: '保存失败：' + err.message });
    }
  }

  async function saveAs() {
    state.workbook.filePath = '';
    await saveFile();
  }

  async function exportCSV() {
    try {
      const sheet = activeSheet();
      let filePath = null;
      if (global.api) {
        const result = await global.api.saveDialog({
          title: '导出 CSV',
          defaultPath: sheet.name + '.csv',
          filters: [{ name: 'CSV 文件', extensions: ['csv'] }]
        });
        if (!result || result.canceled) return;
        filePath = result.filePath;
      }
      if (!filePath) return;
      const text = global.FileIO.buildCSV(state.workbook, state.evalMap, state.workbook.active);
      const result = await global.FileIO.saveText(filePath, text);
      if (!result || result.ok === false) throw new Error(result && result.error || '写入失败');
      global.UI.setStatus('已导出 CSV：' + filePath);
    } catch (err) {
      global.UI.setStatus('导出失败：' + err.message);
      if (global.api) await global.api.messageBox({ type: 'error', message: '导出失败：' + err.message });
    }
  }

  /* ---------------------------------------------------------------- */
  /* 密码锁 / 帮助 / AI 预留                                            */
  /* ---------------------------------------------------------------- */

  function checkAuth() {
    if (!global.api) { state.unlocked = true; return Promise.resolve(); }
    return global.api.authState().then(result => {
      state.hasPassword = !!result.locked;
      const badge = document.getElementById('lock-status');
      badge.textContent = state.hasPassword ? '已设密码' : '未设密码';
      if (!state.hasPassword) { state.unlocked = true; return; }

      const screen = document.getElementById('lock-screen');
      const input = document.getElementById('lock-password');
      const error = document.getElementById('lock-error');
      screen.classList.remove('hidden');
      input.focus();
      input.value = '';
      error.textContent = '';

      const submit = () => {
        global.api.authCheck(input.value).then(res => {
          if (res.ok) {
            state.unlocked = true;
            screen.classList.add('hidden');
            loadFromAutosave();
          } else {
            error.textContent = '密码不正确，请重试';
            input.select();
          }
        });
      };
      document.getElementById('lock-submit').onclick = submit;
      input.onkeydown = e => { if (e.key === 'Enter') submit(); };
    });
  }

  function openLockSetting() {
    if (!global.api) {
      global.UI.setStatus('密码功能请在桌面程序中使用');
      return;
    }
    if (state.hasPassword) {
      global.UI.showModal({
        title: '密码锁设置',
        fields: [
          { key: 'old', label: '当前密码', type: 'password' },
          { key: 'next', label: '新密码（留空表示移除密码）', type: 'password' }
        ],
        note: '这是简易本地密码锁，采用 SHA-256 + 随机盐校验，用于防止他人随手打开，并非高强度加密。',
        okText: '应用',
        onOk: async (values, errorBox) => {
          if (!values.next) {
            const res = await global.api.authClear(values.old);
            errorBox.textContent = res.msg || '';
            if (!res.ok) return false;
            state.hasPassword = false;
            document.getElementById('lock-status').textContent = '未设密码';
            global.UI.setStatus('已移除密码');
            return true;
          }
          const res = await global.api.authSet(values.old, values.next);
          errorBox.textContent = res.msg || '';
          if (!res.ok) return false;
          state.hasPassword = true;
          document.getElementById('lock-status').textContent = '已设密码';
          global.UI.setStatus('密码已更新');
          return true;
        }
      });
    } else {
      global.UI.showModal({
        title: '设置访问密码',
        fields: [
          { key: 'next', label: '新密码', type: 'password' },
          { key: 'confirm', label: '再次输入新密码', type: 'password' }
        ],
        note: '密码只保存在本机配置中，不会上传。遗忘密码后需要手动删除本地配置文件才能重置。',
        onOk: async (values, errorBox) => {
          if (!values.next) { errorBox.textContent = '密码不能为空'; return false; }
          if (values.next !== values.confirm) { errorBox.textContent = '两次输入不一致'; return false; }
          const res = await global.api.authSet('', values.next);
          errorBox.textContent = res.msg || '';
          if (!res.ok) return false;
          state.hasPassword = true;
          document.getElementById('lock-status').textContent = '已设密码';
          global.UI.setStatus('密码已设置，下次启动生效');
          return true;
        }
      });
    }
  }

  function showHelp() {
    global.UI.showModal({
      title: '使用说明',
      fields: [],
      okText: '知道了',
      cancelText: '关闭',
      note: [
        '【基本操作】单击选中，双击或输入字符开始编辑；Enter 下移，Tab 右移。',
        '【选区】按住鼠标拖动或 Shift + 单击选择区域；Ctrl+A 选中数据区域。',
        '【公式】在单元格或编辑栏输入 =SUM(A1:A5) 等公式，支持跨表引用 Sheet2!A1。',
        '【排序筛选】选中列后点“升序/降序”；点“筛选”后点击表头箭头设置条件。',
        '【保存】Ctrl+S 保存为 xlsx；“导出CSV”保存当前工作表。数据也会自动保存本机。',
        '【快捷键】Ctrl+Z/Y 撤销重做，Ctrl+C/X/V 复制剪切粘贴，Ctrl+B/I/U 字体样式，Ctrl+F 查找替换，Ctrl+P 打印。',
        '【右键菜单】在单元格上点右键可打开单元格设置、复制粘贴、插入删除行列与排序筛选。',
        '【功能入口】“表格”菜单含自动生成表格 / 图表；“文件”菜单含打印设置、PDF 互转、格式转换；“工具”菜单含函数向导、绘图板、工作表保护、幻灯片与 Word 文档处理。',
        '【工作区】新建、打开、保存、导出等对话框默认定位到程序所在的“当前文件夹”，状态栏可查看具体路径。',
        '【离线】程序不联网，所有依赖均为开源免费组件，无任何广告与统计。'
      ].join('\n'),
      onOk: () => true
    });
  }

  function showAbout() {
    global.api.version().then(version => {
      global.UI.showModal({
        title: '关于本地表格',
        fields: [],
        okText: '知道了',
        cancelText: '关闭',
        note: [
          '本地表格 v' + version,
          '技术栈：Electron（MIT）+ 原生 HTML/CSS/JS + xlsx-js-style（Apache-2.0）。',
          '所有依赖均为免费开源协议，无付费模块、无订阅、无水印、无广告、无埋点。',
          '数据全部保存在本机，不强制上传任何云端。AI 接口为预留占位，默认不联网。',
          '联系开发者：9068293'
        ].join('\n'),
        onOk: () => true
      });
    });
  }

  function aiPlaceholder() {
    global.AIBridge.callAI('', {}).then(result => {
      global.UI.showModal({
        title: 'AI 接口（预留）',
        fields: [],
        okText: '知道了',
        cancelText: '关闭',
        note: result.error + '\n\n接口位置：src/js/ai-bridge.js 的 callAI() 方法，注释中已给出接入示例。',
        onOk: () => true
      });
    });
  }

  /* ---------------------------------------------------------------- */
  /* 事件绑定                                                          */
  /* ---------------------------------------------------------------- */

  function bindGlobalEvents() {
    document.addEventListener('keydown', handleKeyDown);
    document.addEventListener('paste', e => {
      const el = document.activeElement;
      if (state.editingInput || (el && (el.tagName === 'INPUT' || el.tagName === 'TEXTAREA'))) return;
      const text = e.clipboardData && e.clipboardData.getData('text/plain');
      if (!text) return;
      e.preventDefault();
      pasteText(text);
    });

    document.getElementById('btn-add-sheet').addEventListener('click', addSheet);
    document.getElementById('btn-lock-setting').addEventListener('click', openLockSetting);
    document.getElementById('btn-about').addEventListener('click', showAbout);
    document.getElementById('formula-input').addEventListener('input', updateFormulaSuggest);
    document.getElementById('formula-input').addEventListener('blur', () => setTimeout(hideFormulaSuggest, 150));
    document.getElementById('formula-input').addEventListener('keydown', e => {
      const suggestBox = document.getElementById('formula-suggest');
      const suggestOpen = suggestBox && !suggestBox.classList.contains('hidden') && suggestItems.length;
      if (suggestOpen) {
        if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
          e.preventDefault(); e.stopPropagation();
          suggestIndex = (suggestIndex + (e.key === 'ArrowDown' ? 1 : -1) + suggestItems.length) % suggestItems.length;
          suggestBox.querySelectorAll('.fs-item').forEach((el, i) => el.classList.toggle('active', i === suggestIndex));
          return;
        }
        if (e.key === 'Enter' || e.key === 'Tab') {
          e.preventDefault(); e.stopPropagation();
          acceptFormulaSuggest(suggestIndex);
          return;
        }
        if (e.key === 'Escape') {
          e.preventDefault(); e.stopPropagation(); hideFormulaSuggest(); return;
        }
      }
      if (e.key === 'Enter') {
        e.preventDefault();
        if (!canEdit()) { updateFormulaBar(); return; }
        pushUndo();
        const target = activeAnchor();
        activeSheet().setValue(target.r, target.c, e.target.value);
        recompute();
        render();
        markDirty();
        moveSelection(1, 0, false);
      } else if (e.key === 'Escape') {
        e.preventDefault();
        updateFormulaBar();
        e.target.blur();
      }
      e.stopPropagation();
    });

    if (global.api) {
      global.api.onOpenFile(filePath => { openFile(filePath); });
    }
  }

  function handleKeyDown(e) {
    if (state.editingInput) return;
    const el = document.activeElement;
    if (el && (el.tagName === 'INPUT' || el.tagName === 'TEXTAREA' || el.tagName === 'SELECT')) return;

    const mod = e.ctrlKey || e.metaKey;
    const key = e.key;

    if (mod) {
      const lower = key.toLowerCase();
      if (lower === 'n') { e.preventDefault(); newFile(); return; }
      if (lower === 'o') { e.preventDefault(); openFile(); return; }
      if (lower === 's') { e.preventDefault(); if (e.shiftKey) saveAs(); else saveFile(); return; }
      if (lower === 'z') { e.preventDefault(); undo(); return; }
      if (lower === 'y') { e.preventDefault(); redo(); return; }
      if (lower === 'c') { e.preventDefault(); copy(false); return; }
      if (lower === 'x') { e.preventDefault(); copy(true); return; }
      if (lower === 'a') { e.preventDefault(); selectAll(); return; }
      if (lower === 'b') { e.preventDefault(); toggleStyle('bold'); return; }
      if (lower === 'i') { e.preventDefault(); toggleStyle('italic'); return; }
      if (lower === 'u') { e.preventDefault(); toggleStyle('underline'); return; }
      if (lower === 'p') { e.preventDefault(); extActions.printSheet(); return; }
      if (lower === 'f') { e.preventDefault(); openFind(); return; }
      // Ctrl+V 交给 paste 事件处理，不能 preventDefault
      return;
    }

    if (key === 'Delete' || key === 'Backspace') { e.preventDefault(); clear(); return; }
    if (key === 'F2') { e.preventDefault(); startEdit(state.activeCell.r, state.activeCell.c); return; }
    if (key === 'Enter') { e.preventDefault(); moveSelection(1, 0, false); return; }
    if (key === 'Tab') { e.preventDefault(); moveSelection(0, 1, false); return; }
    if (key === 'Escape') { e.preventDefault(); global.UI.setStatus('就绪'); return; }

    if (key === 'ArrowUp') { e.preventDefault(); moveSelection(-1, 0, e.shiftKey); return; }
    if (key === 'ArrowDown') { e.preventDefault(); moveSelection(1, 0, e.shiftKey); return; }
    if (key === 'ArrowLeft') { e.preventDefault(); moveSelection(0, -1, e.shiftKey); return; }
    if (key === 'ArrowRight') { e.preventDefault(); moveSelection(0, 1, e.shiftKey); return; }

    // 直接输入可打印字符进入编辑
    if (key.length === 1 && !e.altKey) {
      e.preventDefault();
      startEdit(state.activeCell.r, state.activeCell.c, key);
    }
  }

  /* ---------------------------------------------------------------- */
  /* 扩展功能入口                                                      */
  /* ---------------------------------------------------------------- */

  /** 函数向导插入公式到当前单元格 */
  function insertFormula(text) {
    if (!canEdit()) return;
    pushUndo();
    activeSheet().setValue(state.activeCell.r, state.activeCell.c, text);
    recompute();
    render();
    markDirty();
  }

  /** 单元格显示文本：公式取计算结果，用于查找、图表与生成预览 */
  function cellDisplayText(r, c) {
    const sheet = activeSheet();
    const cell = sheet.cell(r, c, false);
    if (!cell) return '';
    if (typeof cell.v === 'string' && cell.v.charAt(0) === '=') {
      const key = sheet.name + '!' + M.addr(r, c);
      return state.evalMap[key] !== undefined ? String(state.evalMap[key]) : '';
    }
    return cell.v === null || cell.v === undefined ? '' : String(cell.v);
  }

  /** 批量修改：只在撤销栈中记录一次 */
  function beginChange() {
    if (!canEdit()) return false;
    pushUndo();
    return true;
  }
  function endChange() {
    recompute();
    render();
    markDirty();
  }
  function changeCell(r, c, value) {
    activeSheet().setValue(r, c, value);
  }
  function applyCells(cells) {
    if (!beginChange()) return false;
    cells.forEach(item => changeCell(item.r, item.c, item.v));
    endChange();
    return true;
  }
  function applySelectionStyle(patch) {
    if (!beginChange()) return false;
    const sheet = activeSheet();
    const sel = state.selection;
    for (let r = sel.r1; r <= sel.r2; r++) {
      for (let c = sel.c1; c <= sel.c2; c++) {
        Object.assign(sheet.cell(r, c, true).s, patch);
      }
    }
    endChange();
  }

  /** 单元格右键菜单 */
  function openCellContextMenu(x, y) {
    const sel = state.selection;
    const count = (sel.r2 - sel.r1 + 1) * (sel.c2 - sel.c1 + 1);
    const item = (label, action, hint, danger) => ({ label, action, hint, danger });
    global.ExtContext.showMenu(x, y, [
      item('单元格设置…', () => openCellSettings(), count + ' 个单元格'),
      { sep: true },
      item('复制', () => copy(false), 'Ctrl+C'),
      item('剪切', () => copy(true), 'Ctrl+X'),
      item('粘贴', () => global.UI.setStatus('请使用 Ctrl+V 粘贴'), 'Ctrl+V'),
      item('清除内容', () => clear(), 'Delete', true),
      { sep: true },
      item('插入行', () => insertRow()),
      item('插入列', () => insertCol()),
      item('删除行', () => deleteRow(), '', true),
      item('删除列', () => deleteCol(), '', true),
      { sep: true },
      item('升序排序', () => sortRows(true)),
      item('降序排序', () => sortRows(false)),
      item('筛选', () => toggleFilter()),
      { sep: true },
      item('查找与替换…', () => openFind(), 'Ctrl+F'),
      item('插入函数…', () => global.ExtConvert.openFunctionWizard())
    ]);
  }

  function openCellSettings() {
    global.ExtContext.openCellSettings({
      style: () => (currentCell() ? currentCell().s : M.defaultStyle()),
      selectionSize: () => (state.selection.r2 - state.selection.r1 + 1) *
        (state.selection.c2 - state.selection.c1 + 1),
      apply: applySelectionStyle,
      status: msg => global.UI.setStatus(msg)
    });
  }

  function openFind() {
    global.ExtFind.open({
      getWorkbook: () => state.workbook,
      getEvalMap: () => state.evalMap,
      getSelection: () => state.selection,
      displayValue: cellDisplayText,
      rawValue: (r, c) => {
        const cell = activeSheet().cell(r, c, false);
        return cell ? cell.v : '';
      },
      select: (r, c) => setSelection(r, c, r, c, false),
      canEdit,
      beginChange,
      changeCell,
      endChange
    });
  }

  function openTableGenerator() {
    global.ExtGenerate.openTable({
      getActive: () => state.activeCell,
      getSelection: () => state.selection,
      getWorkbook: () => state.workbook,
      cellText: cellDisplayText,
      canEdit,
      applyCells,
      status: msg => global.UI.setStatus(msg)
    });
  }

  function openChart() {
    global.ExtGenerate.openChart({
      getWorkbook: () => state.workbook,
      getSelection: () => state.selection,
      cellText: cellDisplayText,
      status: msg => global.UI.setStatus(msg)
    });
  }

  /** 菜单与工具栏共用的新功能动作 */
  const extActions = {
    printSheet: () => global.ExtPrint.printWorkbook(state.workbook, state.evalMap),
    exportPdf: () => global.ExtPrint.exportPdf(state.workbook, state.evalMap, state.workbook.name || '工作簿'),
    openPrintSettings: () => global.ExtPrint.openPrintSettings(state.workbook, state.evalMap, state.workbook.name || '工作簿'),
    openConverter: () => global.ExtConvert.openConverter(),
    openPdfConvert: () => global.ExtPDFConvert.open(),
    openFunctionWizard: () => global.ExtConvert.openFunctionWizard(),
    openFind,
    openCellSettings,
    openTableGenerator,
    openChart,
    openDraw: () => global.ExtDraw.openDraw(),
    toggleProtection: () => global.ExtProtect.openProtection(),
    openSlides: () => global.ExtOffice.openSlides(),
    openWord: () => global.ExtOffice.openWord(),
    openPdfViewer: () => global.ExtPrint.openViewer(),
    openWorkspace: async () => {
      if (!global.api) { global.UI.setStatus('打开工作区请在桌面程序中使用'); return; }
      await global.api.openPath();
      global.UI.setStatus('已打开工作区：' + (state.workspacePath || '当前文件夹'));
    }
  };

  /** 读取默认工作区（程序所在文件夹），显示在状态栏 */
  function loadWorkspaceInfo() {
    if (!global.api || typeof global.api.workspacePath !== 'function') return;
    global.api.workspacePath().then(info => {
      state.workspacePath = (info && info.path) || '';
      const el = document.getElementById('workspace-path');
      if (el && state.workspacePath) {
        el.textContent = '工作区：' + state.workspacePath;
        el.title = '默认工作区（当前文件夹）：' + state.workspacePath;
      }
    });
  }

  /* ---------------------------------------------------------------- */
  /* 启动                                                              */
  /* ---------------------------------------------------------------- */

  async function loadFromAutosave() {
    try {
      const data = await global.Storage.loadAutosave();
      if (data && data.sheets && data.sheets.length) {
        state.workbook = M.Workbook.fromJSON(data);
        state.selection = { r1: 0, c1: 0, r2: 0, c2: 0 };
        state.activeCell = { r: 0, c: 0 };
        state.anchor = { r: 0, c: 0 };
        recompute();
        render();
        global.UI.setStatus('已恢复上次本地自动保存的工作簿');
      } else {
        recompute();
        render();
      }
    } catch (err) {
      recompute();
      render();
      global.UI.setStatus('本地数据读取失败，已创建空白工作簿');
    }
  }

  function init() {
    global.UI.buildMenuBar(Object.assign({}, actions, extActions, {
      newFile, openFile, saveFile, saveAs, exportCSV,
      undo, redo, clear, selectAll,
      copy: () => copy(false), cut: () => copy(true),
      insertRow, deleteRow, insertCol, deleteCol,
      sortAsc: () => sortRows(true), sortDesc: () => sortRows(false),
      toggleFilter,
      openLockSetting, aiPlaceholder, showHelp, showAbout,
      quit: () => window.close()
    }));

    global.UI.buildToolBar(Object.assign({}, actions, extActions, {
      newFile, openFile, saveFile, saveAs, exportCSV,
      undo, redo,
      copy: () => copy(false), cut: () => copy(true),
      paste: () => global.UI.setStatus('请使用 Ctrl+V 粘贴'),
      clear,
      insertRow, deleteRow, insertCol, deleteCol,
      sortAsc: () => sortRows(true), sortDesc: () => sortRows(false),
      toggleFilter,
      openLockSetting, aiPlaceholder, showHelp
    }));

    global.Grid.callbacks.onSelect = setSelection;
    global.Grid.callbacks.onEditRequest = (r, c) => startEdit(r, c);
    global.Grid.callbacks.onRowHeader = r => setSelection(r, 0, r, activeSheet().colCount - 1, false);
    global.Grid.callbacks.onColHeader = c => setSelection(0, c, activeSheet().rowCount - 1, c, false);
    global.Grid.callbacks.onSelectAll = selectAll;
    global.Grid.callbacks.onFilterClick = onFilterClick;
    global.Grid.callbacks.onContextMenu = (r, c, e) => {
      e.preventDefault();
      const sel = state.selection;
      const inside = r >= sel.r1 && r <= sel.r2 && c >= sel.c1 && c <= sel.c2;
      if (!inside) {
        state.activeCell = { r, c };
        state.anchor = { r, c };
        state.selection = { r1: r, c1: c, r2: r, c2: c };
        render();
      }
      openCellContextMenu(e.clientX, e.clientY);
    };

    global.Grid.mount(document.getElementById('grid-host'));
    bindGlobalEvents();
    loadWorkspaceInfo();

    checkAuth().then(() => {
      if (state.unlocked) loadFromAutosave();
    });
  }

  // 暴露给调试与后续扩展使用
  global.App = {
    state,
    init,
    openFile,
    newFile,
    saveFile,
    render,
    recompute,
    insertFormula,
    canEdit,
    aiBridge: global.AIBridge
  };

  document.addEventListener('DOMContentLoaded', init);

})(window);
