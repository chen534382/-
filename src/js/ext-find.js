/**
 * ext-find.js —— 查找与替换
 * ------------------------------------------------------------
 * 支持：区分大小写 / 全字匹配 / 搜索公式原文 / 按行或按列 / 选区范围。
 * 本模块不直接修改数据，所有变更通过 app.js 注入的 ctx 回调完成，
 * 以便统一撤销栈、重算公式、自动保存与工作表保护检查。
 */

(function (global) {
  'use strict';

  function open(ctx) {
    document.querySelectorAll('.find-mask').forEach(x => x.remove());

    const root = document.getElementById('extension-root') || document.body;
    const mask = document.createElement('div');
    mask.className = 'ext-mask find-mask';
    mask.innerHTML =
      '<div class="ext-panel">' +
      '  <div class="ext-head"><h3>查找与替换</h3><button class="ext-close">关闭</button></div>' +
      '  <label class="ext-field">查找内容</label>' +
      '  <input class="ext-input ext-search find-what" placeholder="输入要查找的文字或数值">' +
      '  <label class="ext-field">替换为</label>' +
      '  <input class="ext-input ext-search find-with" placeholder="留空表示删除匹配内容">' +
      '  <div class="cs-checks find-checks">' +
      '    <label><input type="checkbox" class="find-case"> 区分大小写</label>' +
      '    <label><input type="checkbox" class="find-whole"> 全字匹配</label>' +
      '    <label><input type="checkbox" class="find-formula"> 搜索公式原文</label>' +
      '  </div>' +
      '  <div class="ext-toolrow">' +
      '    <label class="ext-inline">范围<select class="ext-select find-scope" style="width:118px">' +
      '      <option value="sheet">当前工作表</option><option value="selection">当前选区</option>' +
      '    </select></label>' +
      '    <label class="ext-inline">顺序<select class="ext-select find-order" style="width:96px">' +
      '      <option value="row">按行</option><option value="col">按列</option>' +
      '    </select></label>' +
      '  </div>' +
      '  <div class="ext-toolrow">' +
      '    <button class="ext-btn find-prev">上一个</button>' +
      '    <button class="ext-btn primary find-next">查找下一个</button>' +
      '    <button class="ext-btn find-replace">替换当前</button>' +
      '    <button class="ext-btn find-all">全部替换</button>' +
      '  </div>' +
      '  <div class="ext-note find-result">请输入查找内容后点击“查找下一个”。</div>' +
      '  <div class="ext-foot">查找与替换均在本机内存与本地文件中完成，不涉及网络。</div>' +
      '</div>';
    root.appendChild(mask);

    const q = sel => mask.querySelector(sel);
    const what = q('.find-what');
    q('.ext-close').onclick = () => mask.remove();
    mask.onclick = e => { if (e.target === mask) mask.remove(); };
    what.focus();

    let matches = [];
    let current = -1;

    function cellText(r, c) {
      const raw = q('.find-formula').checked ? ctx.rawValue(r, c) : ctx.displayValue(r, c);
      return raw === null || raw === undefined ? '' : String(raw);
    }

    function hit(text, needle) {
      if (!q('.find-case').checked) { text = text.toLowerCase(); needle = needle.toLowerCase(); }
      if (!q('.find-whole').checked) return text.indexOf(needle) >= 0;
      let at = text.indexOf(needle);
      const wordChar = ch => /[\w\u4e00-\u9fa5]/.test(ch || '');
      while (at >= 0) {
        const before = text.charAt(at - 1);
        const after = text.charAt(at + needle.length);
        if (!wordChar(before) && !wordChar(after)) return true;
        at = text.indexOf(needle, at + 1);
      }
      return false;
    }

    function collect() {
      const needle = what.value;
      if (!needle) { q('.find-result').textContent = '请输入查找内容。'; return []; }
      const sheet = ctx.getWorkbook().activeSheet;
      const sel = q('.find-scope').value === 'selection' ? ctx.getSelection() : null;
      const byCol = q('.find-order').value === 'col';
      const r1 = sel ? sel.r1 : 0, r2 = sel ? sel.r2 : sheet.rowCount - 1;
      const c1 = sel ? sel.c1 : 0, c2 = sel ? sel.c2 : sheet.colCount - 1;
      const found = [];
      const rLimit = byCol ? sheet.colCount : sheet.rowCount;
      const cLimit = byCol ? sheet.rowCount : sheet.colCount;
      for (let a = 0; a <= rLimit && found.length < 20000; a++) {
        for (let b = 0; b <= cLimit && found.length < 20000; b++) {
          const r = byCol ? b : a;
          const c = byCol ? a : b;
          if (r < r1 || r > r2 || c < c1 || c > c2) continue;
          if (hit(cellText(r, c), needle)) found.push({ r, c });
        }
      }
      return found;
    }

    function selectAt(index) {
      if (!matches.length) return;
      current = (index + matches.length) % matches.length;
      const cell = matches[current];
      ctx.select(cell.r, cell.c);
      q('.find-result').textContent = '第 ' + (current + 1) + ' / ' + matches.length + ' 个匹配：' +
        ctx.getWorkbook().activeSheet.name + '!' + global.SheetModel.addr(cell.r, cell.c);
    }

    function searchNext(step) {
      const fresh = collect();
      if (!fresh.length) {
        matches = []; current = -1;
        q('.find-result').textContent = what.value ? '未找到匹配内容。' : '请输入查找内容。';
        return;
      }
      const key = m => m.r + ':' + m.c;
      const anchor = matches[current] ? key(matches[current]) : null;
      matches = fresh;
      let next = step > 0 ? 0 : matches.length - 1;
      if (anchor) {
        const at = matches.findIndex(m => key(m) === anchor);
        if (at >= 0) next = (at + step + matches.length) % matches.length;
      }
      selectAt(next);
    }

    q('.find-next').onclick = () => searchNext(1);
    q('.find-prev').onclick = () => searchNext(-1);
    what.addEventListener('keydown', e => {
      if (e.key === 'Enter') { e.preventDefault(); searchNext(e.shiftKey ? -1 : 1); }
    });

    q('.find-replace').onclick = () => {
      if (!matches.length || current < 0 || !ctx.canEdit()) {
        q('.find-result').textContent = '请先查找，且确保工作表未受保护。';
        return;
      }
      const cell = matches[current];
      ctx.beginChange();
      ctx.changeCell(cell.r, cell.c, q('.find-with').value);
      ctx.endChange();
      searchNext(1);
    };

    q('.find-all').onclick = () => {
      if (!ctx.canEdit()) { q('.find-result').textContent = '工作表已保护，无法替换。'; return; }
      const list = collect();
      if (!list.length) { q('.find-result').textContent = '未找到可替换的内容。'; return; }
      const replacement = q('.find-with').value;
      ctx.beginChange();
      list.forEach(cell => ctx.changeCell(cell.r, cell.c, replacement));
      ctx.endChange();
      matches = []; current = -1;
      q('.find-result').textContent = '已替换 ' + list.length + ' 个单元格。';
    };
  }

  global.ExtFind = { open };

})(window);
