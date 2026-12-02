/**
 * grid.js —— 表格网格渲染与鼠标交互
 * ------------------------------------------------------------
 * 使用普通 table 渲染，列头/行头通过 position:sticky 固定。
 * 渲染层不保存业务数据，只负责把 App 传入的状态画出来，
 * 所有操作都通过 Grid.callbacks 回调给 App 处理。
 */

(function (global) {
  'use strict';

  const M = global.SheetModel;
  let host = null;
  let lastSheet = null;
  let dragging = false;
  let dragAnchor = null;

  /** 由 app.js 注入的回调 */
  const callbacks = {
    onSelect: null,          // (r1,c1,r2,c2,extend)
    onSelectEnd: null,       // () 鼠标松开、选区确定（格式刷在此应用）
    onRowHeader: null,       // (row)
    onColHeader: null,       // (col)
    onSelectAll: null,       // ()
    onEditRequest: null,     // (row,col)
    onFilterClick: null,     // (col, buttonElement)
    onContextMenu: null      // (row,col,event)
  };

  /** 把计算结果显示成文本：小数位、数字格式统一由数据模型处理 */
  function displayText(value, style) {
    return M.formatDisplay(value, style);
  }

  function mount(element) {
    host = element;

    host.addEventListener('mousedown', handleMouseDown);
    host.addEventListener('mousemove', handleMouseMove);
    host.addEventListener('dblclick', handleDoubleClick);
    host.addEventListener('contextmenu', handleContextMenu);
    document.addEventListener('mouseup', () => {
      if (dragging && callbacks.onSelectEnd) callbacks.onSelectEnd();
      dragging = false;
      dragAnchor = null;
    });
  }

  function handleMouseDown(e) {
    // 筛选按钮单独处理
    const filterBtn = e.target.closest('.filter-arrow');
    if (filterBtn && callbacks.onFilterClick) {
      e.preventDefault();
      e.stopPropagation();
      callbacks.onFilterClick(Number(filterBtn.dataset.col), filterBtn);
      return;
    }

    const td = e.target.closest('td[data-r]');
    if (td) {
      const r = Number(td.dataset.r), c = Number(td.dataset.c);
      if (e.button !== 0) return;
      e.preventDefault();
      dragging = true;
      dragAnchor = { r, c };
      if (callbacks.onSelect) callbacks.onSelect(r, c, r, c, e.shiftKey);
      return;
    }

    const rowTh = e.target.closest('th[data-row]');
    if (rowTh && callbacks.onRowHeader) {
      e.preventDefault();
      callbacks.onRowHeader(Number(rowTh.dataset.row));
      if (callbacks.onSelectEnd) callbacks.onSelectEnd();
      return;
    }

    const colTh = e.target.closest('th[data-col]');
    if (colTh && callbacks.onColHeader) {
      e.preventDefault();
      callbacks.onColHeader(Number(colTh.dataset.col));
      if (callbacks.onSelectEnd) callbacks.onSelectEnd();
      return;
    }

    if (e.target.closest('th.corner') && callbacks.onSelectAll) {
      e.preventDefault();
      callbacks.onSelectAll();
      if (callbacks.onSelectEnd) callbacks.onSelectEnd();
    }
  }

  function handleMouseMove(e) {
    if (!dragging || !dragAnchor) return;
    const td = e.target.closest('td[data-r]');
    if (!td) return;
    const r = Number(td.dataset.r), c = Number(td.dataset.c);
    if (callbacks.onSelect) callbacks.onSelect(dragAnchor.r, dragAnchor.c, r, c, true);
  }

  function handleDoubleClick(e) {
    const td = e.target.closest('td[data-r]');
    if (!td || !callbacks.onEditRequest) return;
    e.preventDefault();
    callbacks.onEditRequest(Number(td.dataset.r), Number(td.dataset.c));
  }

  function handleContextMenu(e) {
    const td = e.target.closest('td[data-r]');
    if (!td || !callbacks.onContextMenu) return;
    callbacks.onContextMenu(Number(td.dataset.r), Number(td.dataset.c), e);
  }

  /** 全量重绘（数据变化、切换工作表、结构变化后调用） */
  function render(ctx) {
    if (!host) return;
    const scrollLeft = host.scrollLeft;
    const scrollTop = host.scrollTop;

    const workbook = ctx.workbook;
    const sheet = workbook.activeSheet;
    lastSheet = sheet;
    const evalMap = ctx.evalMap || {};
    const selection = ctx.selection;
    const active = ctx.activeCell;
    const hidden = new Set(sheet.hiddenRows || []);
    // 合并区：按左上角索引，渲染时用 colspan / rowspan 撑开
    const mergeByAnchor = {};
    (sheet.merges || []).forEach(m => { mergeByAnchor[m.r1 + ':' + m.c1] = m; });
    const highlightedCols = new Set();
    const highlightedRows = new Set();
    if (selection) {
      for (let c = selection.c1; c <= selection.c2; c++) highlightedCols.add(c);
      for (let r = selection.r1; r <= selection.r2; r++) highlightedRows.add(r);
    }

    const table = document.createElement('table');
    table.className = 'grid-table';

    /* --- 表头 --- */
    const thead = document.createElement('thead');
    const headRow = document.createElement('tr');
    const corner = document.createElement('th');
    corner.className = 'corner';
    headRow.appendChild(corner);

    const colFragment = document.createDocumentFragment();
    for (let c = 0; c < sheet.colCount; c++) {
      const th = document.createElement('th');
      th.dataset.col = String(c);
      th.textContent = M.colToLetter(c);
      const width = sheet.colWidths[c] || 100;
      th.style.width = width + 'px';
      th.style.minWidth = width + 'px';
      if (highlightedCols.has(c)) th.classList.add('col-highlight');
      colFragment.appendChild(th);
    }
    headRow.appendChild(colFragment);
    thead.appendChild(headRow);
    table.appendChild(thead);

    /* --- 表体 --- */
    const tbody = document.createElement('tbody');
    const bodyFragment = document.createDocumentFragment();

    for (let r = 0; r < sheet.rowCount; r++) {
      const tr = document.createElement('tr');
      if (hidden.has(r)) tr.style.display = 'none';

      const height = sheet.rowHeights[r] || 26;
      tr.style.height = height + 'px';

      const rowTh = document.createElement('th');
      rowTh.dataset.row = String(r);
      rowTh.textContent = String(r + 1);
      if (highlightedRows.has(r)) rowTh.classList.add('row-highlight');
      tr.appendChild(rowTh);

      for (let c = 0; c < sheet.colCount; c++) {
        // 被合并区覆盖的单元格不再生成 td，交给左上角的 colspan/rowspan
        if (sheet.isMergeCovered(r, c)) continue;
        const merge = mergeByAnchor[r + ':' + c];

        const td = document.createElement('td');
        td.dataset.r = String(r);
        td.dataset.c = String(c);
        if (merge) {
          const spanR = merge.r2 - merge.r1 + 1;
          const spanC = merge.c2 - merge.c1 + 1;
          if (spanR > 1) td.rowSpan = spanR;
          if (spanC > 1) td.colSpan = spanC;
          let totalW = 0, totalH = 0;
          for (let cc = merge.c1; cc <= merge.c2; cc++) totalW += sheet.colWidths[cc] || 100;
          for (let rr = merge.r1; rr <= merge.r2; rr++) totalH += sheet.rowHeights[rr] || 26;
          td.style.width = totalW + 'px';
          td.style.minWidth = totalW + 'px';
          td.style.height = totalH + 'px';
          td.classList.add('cell-merged');
        } else {
          const width = sheet.colWidths[c] || 100;
          td.style.width = width + 'px';
          td.style.minWidth = width + 'px';
          td.style.height = height + 'px';
        }

        const address = M.addr(r, c);
        const cell = sheet.cell(r, c, false);
        const raw = cell ? cell.v : '';
        const computed = evalMap[sheet.name + '!' + address];
        const value = (typeof raw === 'string' && raw.charAt(0) === '=')
          ? (computed === undefined ? raw : computed)
          : raw;

        // 工作表保护：显式解锁的单元格用浅绿色提示
        if (sheet.protected && sheet.unlockedCells[address]) td.classList.add('unlocked-cell');

        const content = document.createElement('span');
        content.className = 'cell-content';
        content.textContent = displayText(value, cell ? cell.s : null);
        td.appendChild(content);

        if (cell) {
          const s = cell.s;
          content.style.fontFamily = s.font;
          content.style.fontSize = s.size + 'px';
          content.style.fontWeight = s.bold ? '700' : '400';
          content.style.fontStyle = s.italic ? 'italic' : 'normal';
          content.style.textDecoration = s.underline ? 'underline' : 'none';
          content.style.color = s.color;
          content.style.textAlign = s.align;
          td.style.verticalAlign = s.valign;
          if (s.bg && s.bg.toLowerCase() !== '#ffffff') {
            td.style.backgroundColor = s.bg;
            td.classList.add('has-custom-bg');
          }
          if (s.border) {
            const width = M.BORDER_WIDTHS.indexOf(s.borderWidth) >= 0 ? s.borderWidth : 'thin';
            td.classList.add('cell-border', 'cell-border-' + width);
          }
          if (global.FormulaEngine && global.FormulaEngine.isError(value)) td.classList.add('cell-error');
        }

        // 合并块与选区有交集时整块高亮，活动格落在块内时整块显示焦点框
        const selOverlap = selection && (merge
          ? !(merge.r2 < selection.r1 || merge.r1 > selection.r2 ||
              merge.c2 < selection.c1 || merge.c1 > selection.c2)
          : (r >= selection.r1 && r <= selection.r2 && c >= selection.c1 && c <= selection.c2));
        if (selOverlap) td.classList.add('cell-selected');
        const inActive = active && (merge
          ? (active.r >= merge.r1 && active.r <= merge.r2 &&
             active.c >= merge.c1 && active.c <= merge.c2)
          : (active.r === r && active.c === c));
        if (inActive) td.classList.add('cell-active');

        // 筛选下拉箭头
        if (sheet.filter && sheet.filter.range && r === sheet.filter.range.r1 &&
            c >= sheet.filter.range.c1 && c <= sheet.filter.range.c2) {
          const arrow = document.createElement('button');
          arrow.className = 'filter-arrow';
          arrow.dataset.col = String(c);
          arrow.title = '筛选该列';
          arrow.textContent = '▾';
          td.appendChild(arrow);
        }

        tr.appendChild(td);
      }
      bodyFragment.appendChild(tr);
    }

    tbody.appendChild(bodyFragment);
    table.appendChild(tbody);

    host.innerHTML = '';
    host.appendChild(table);
    host.scrollLeft = scrollLeft;
    host.scrollTop = scrollTop;
  }

  /** 进入单元格编辑状态：在指定单元格内插入输入框 */
  function beginEdit(row, col, initialValue) {
    const td = getCellElement(row, col);
    if (!td) return null;
    const input = document.createElement('input');
    input.className = 'cell-editor';
    input.type = 'text';
    input.spellcheck = false;
    input.value = initialValue === null || initialValue === undefined ? '' : String(initialValue);
    td.innerHTML = '';
    td.appendChild(input);
    input.focus();
    input.select();
    return input;
  }

  function getCellElement(row, col) {
    if (!host) return null;
    // 合并区内的单元格统一映射到可编辑的左上角
    const point = (lastSheet && lastSheet.mergeAnchor)
      ? lastSheet.mergeAnchor(row, col) : { r: row, c: col };
    return host.querySelector('td[data-r="' + point.r + '"][data-c="' + point.c + '"]');
  }

  /** 把选区滚动到可见区域 */
  function scrollToCell(row, col) {
    if (!host) return;
    const td = getCellElement(row, col);
    if (!td) return;
    const left = td.offsetLeft;
    const top = td.offsetTop;
    const right = left + td.offsetWidth;
    const bottom = top + td.offsetHeight;
    if (left < host.scrollLeft) host.scrollLeft = left;
    else if (right > host.scrollLeft + host.clientWidth) host.scrollLeft = right - host.clientWidth;
    if (top < host.scrollTop) host.scrollTop = top;
    else if (bottom > host.scrollTop + host.clientHeight) host.scrollTop = bottom - host.clientHeight;
  }

  global.Grid = {
    mount,
    render,
    beginEdit,
    getCellElement,
    scrollToCell,
    callbacks
  };

})(window);
