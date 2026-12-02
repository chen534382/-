/**
 * ext-convert.js —— 格式转换与函数向导
 * ------------------------------------------------------------
 * 格式转换：xlsx / csv / json / txt 之间的本地互转，不经过网络。
 * 函数向导：展示内置函数分类、用法与说明，可一键插入当前单元格。
 */

(function (global) {
  'use strict';

  const FORMATS = [
    { id: 'xlsx', label: 'Excel 工作簿（.xlsx）', ext: 'xlsx' },
    { id: 'csv', label: 'CSV 逗号分隔（.csv）', ext: 'csv' },
    { id: 'json', label: 'JSON 数据（.json）', ext: 'json' },
    { id: 'txt', label: 'TXT 制表符文本（.txt）', ext: 'txt' }
  ];

  function extOf(name) {
    const m = /\.([^.]+)$/.exec(String(name || ''));
    return m ? m[1].toLowerCase() : '';
  }

  /** 把工作簿写成指定格式，返回 ArrayBuffer 或字符串 */
  function serialize(wb, evalMap, format) {
    if (format === 'xlsx') return global.FileIO.buildXLSX(wb, evalMap);
    if (format === 'csv') return global.FileIO.buildCSV(wb, evalMap, wb.active);
    if (format === 'json') return global.FileIO.buildJSON(wb, evalMap);
    if (format === 'txt') return global.FileIO.buildTXT(wb, evalMap, wb.active);
    throw new Error('不支持的目标格式：' + format);
  }

  /* ---------------------------------------------------------------- */
  /* 格式转换面板                                                       */
  /* ---------------------------------------------------------------- */

  function openConverter() {
    const root = document.getElementById('extension-root') || document.body;
    const mask = document.createElement('div');
    mask.className = 'ext-mask';
    mask.innerHTML =
      '<div class="ext-panel">' +
      '  <div class="ext-head"><h3>格式转换</h3><button class="ext-close">关闭</button></div>' +
      '  <label class="ext-field">数据来源</label>' +
      '  <select class="ext-select ext-source">' +
      '    <option value="current">当前工作簿</option>' +
      '    <option value="file">本地文件…</option>' +
      '  </select>' +
      '  <div class="ext-fileline hidden"><span class="ext-filename">尚未选择文件</span><button class="ext-btn ext-pick">选择文件</button></div>' +
      '  <label class="ext-field">目标格式</label>' +
      '  <div class="ext-formatlist">' +
      FORMATS.map((f, i) => '<button class="ext-btn ext-format' + (i === 0 ? ' active' : '') + '" data-format="' + f.id + '">' + f.label + '</button>').join('') +
      '  </div>' +
      '  <div class="ext-note">转换全部在本机完成。公式单元格按当前计算结果导出为普通值；“当前工作簿 → JSON”会保留公式文本。</div>' +
      '  <div class="ext-actions"><button class="ext-btn primary ext-run">开始转换并保存</button></div>' +
      '</div>';
    root.appendChild(mask);

    let source = 'current';
    let target = 'xlsx';
    let sourceFile = null;

    const sourceSelect = mask.querySelector('.ext-source');
    const fileLine = mask.querySelector('.ext-fileline');
    sourceSelect.onchange = e => {
      source = e.target.value;
      fileLine.classList.toggle('hidden', source !== 'file');
    };

    mask.querySelector('.ext-pick').onclick = async () => {
      if (!global.api) { global.UI.setStatus('选择本地文件请在桌面程序中使用'); return; }
      const r = await global.api.openDialog({
        title: '选择要转换的文件',
        properties: ['openFile'],
        filters: [
          { name: '支持的表格文件', extensions: ['xlsx', 'xlsm', 'csv', 'json', 'txt'] },
          { name: '所有文件', extensions: ['*'] }
        ]
      });
      if (!r || r.canceled) return;
      sourceFile = r.filePaths[0];
      mask.querySelector('.ext-filename').textContent = sourceFile;
    };

    mask.querySelectorAll('.ext-format').forEach(btn => {
      btn.onclick = () => {
        target = btn.dataset.format;
        mask.querySelectorAll('.ext-format').forEach(b => b.classList.toggle('active', b === btn));
      };
    });

    mask.querySelector('.ext-run').onclick = async () => {
      try {
        let wb;
        if (source === 'file') {
          if (!sourceFile) { global.UI.setStatus('请先选择要转换的文件'); return; }
          const res = await global.FileIO.readPath(sourceFile);
          wb = res;
        } else {
          wb = global.App.state.workbook;
        }
        const evalMap = global.FormulaEngine.evaluateAll(wb);
        const data = serialize(wb, evalMap, target);
        if (!global.api) { global.UI.setStatus('保存文件请在桌面程序中使用'); return; }
        const targetExt = FORMATS.find(f => f.id === target).ext;
        let defaultName = (wb.name || '工作簿').replace(/\.[^.]+$/, '') + '.' + targetExt;
        if (sourceFile) defaultName = sourceFile.replace(/\.[^.]+$/, '') + '.' + targetExt;
        const out = await global.api.saveDialog({
          title: '保存转换结果',
          defaultPath: defaultName,
          filters: [{ name: FORMATS.find(f => f.id === target).label, extensions: [targetExt] }]
        });
        if (!out || out.canceled) return;
        const saveResult = typeof data === 'string'
          ? await global.FileIO.saveText(out.filePath, data)
          : await global.FileIO.saveBuffer(out.filePath, data);
        if (saveResult && saveResult.ok === false) throw new Error(saveResult.error || '写入失败');
        global.UI.setStatus('转换完成：' + out.filePath);
        mask.remove();
      } catch (err) {
        global.UI.setStatus('转换失败：' + err.message);
      }
    };

    mask.querySelector('.ext-close').onclick = () => mask.remove();
    mask.onclick = e => { if (e.target === mask) mask.remove(); };
  }

  /* ---------------------------------------------------------------- */
  /* 函数向导面板                                                       */
  /* ---------------------------------------------------------------- */

  function openFunctionWizard() {
    const root = document.getElementById('extension-root') || document.body;
    const list = global.FormulaEngine.functionList || [];
    const categories = ['全部'].concat(Array.from(new Set(list.map(f => f.category))));

    const mask = document.createElement('div');
    mask.className = 'ext-mask';
    mask.innerHTML =
      '<div class="ext-panel ext-panel-wide">' +
      '  <div class="ext-head"><h3>函数向导</h3><button class="ext-close">关闭</button></div>' +
      '  <div class="ext-toolrow">' +
      '    <input class="ext-input ext-search" placeholder="搜索函数名称或说明">' +
      categories.map((c, i) => '<button class="ext-btn ext-cat' + (i === 0 ? ' active' : '') + '" data-cat="' + c + '">' + c + '</button>').join('') +
      '  </div>' +
      '  <div class="ext-funcbody">' +
      '    <div class="ext-funclist"></div>' +
      '    <div class="ext-funcdetail">' +
      '      <h4 class="ext-funcname">选择一个函数</h4>' +
      '      <p class="ext-funcusage"></p>' +
      '      <p class="ext-funcdesc"></p>' +
      '      <div class="ext-note">示例：在编辑栏输入 <code>=SUM(A1:A5)</code>。本程序全部函数为内置实现，不调用任何在线服务。</div>' +
      '      <button class="ext-btn primary ext-insert">插入到当前单元格</button>' +
      '    </div>' +
      '  </div>' +
      '</div>';
    root.appendChild(mask);

    const listHost = mask.querySelector('.ext-funclist');
    const nameEl = mask.querySelector('.ext-funcname');
    const usageEl = mask.querySelector('.ext-funcusage');
    const descEl = mask.querySelector('.ext-funcdesc');
    const insertBtn = mask.querySelector('.ext-insert');
    let category = '全部';
    let keyword = '';
    let selected = null;

    function renderList() {
      listHost.innerHTML = '';
      list.filter(f => (category === '全部' || f.category === category) &&
        (!keyword || (f.name + f.desc + f.usage).toLowerCase().indexOf(keyword.toLowerCase()) >= 0))
        .forEach(f => {
          const btn = document.createElement('button');
          btn.className = 'ext-funcitem' + (selected && selected.name === f.name ? ' active' : '');
          btn.innerHTML = '<b>' + f.name + '</b><span>' + f.desc + '</span>';
          btn.onclick = () => {
            selected = f;
            nameEl.textContent = f.name + '（' + f.category + '）';
            usageEl.textContent = '用法：' + f.usage;
            descEl.textContent = '说明：' + f.desc;
            renderList();
          };
          listHost.appendChild(btn);
        });
    }

    mask.querySelector('.ext-search').oninput = e => { keyword = e.target.value.trim(); renderList(); };
    mask.querySelectorAll('.ext-cat').forEach(btn => {
      btn.onclick = () => {
        category = btn.dataset.cat;
        mask.querySelectorAll('.ext-cat').forEach(b => b.classList.toggle('active', b === btn));
        renderList();
      };
    });

    insertBtn.onclick = () => {
      if (!selected) { global.UI.setStatus('请先选择一个函数'); return; }
      const openParen = selected.usage.indexOf('(');
      const formula = openParen >= 0 ? '=' + selected.name + '(' : '=' + selected.name + '()';
      if (global.App && typeof global.App.insertFormula === 'function') {
        global.App.insertFormula(formula);
        global.UI.setStatus('已插入函数：' + selected.name + '，请补齐参数');
      } else {
        global.UI.setStatus('当前环境不支持插入，请手动输入：' + formula);
      }
      mask.remove();
    };

    renderList();
    mask.querySelector('.ext-close').onclick = () => mask.remove();
    mask.onclick = e => { if (e.target === mask) mask.remove(); };
  }

  global.ExtConvert = { openConverter, openFunctionWizard, serialize };

})(window);
