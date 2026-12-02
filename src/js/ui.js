/**
 * ui.js —— 菜单栏、工具栏、弹窗、筛选面板、工作表标签
 * ------------------------------------------------------------
 * 只负责界面渲染与事件转发，不处理业务逻辑。
 */

(function (global) {
  'use strict';

  /** 字体列表：显示中文名称，value 仍为系统字体标识，保证写入 xlsx 后兼容 */
  const FONT_LIST = [
    { value: 'Microsoft YaHei', label: '微软雅黑' },
    { value: 'SimSun', label: '宋体' },
    { value: 'SimHei', label: '黑体' },
    { value: 'KaiTi', label: '楷体' },
    { value: 'FangSong', label: '仿宋' },
    { value: 'DengXian', label: '等线' },
    { value: 'Arial', label: 'Arial（西文）' },
    { value: 'Calibri', label: 'Calibri（西文）' },
    { value: 'Times New Roman', label: 'Times New Roman（西文）' },
    { value: 'Consolas', label: 'Consolas（等宽）' }
  ];
  const SIZE_LIST = [9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36];

  /** 生成工具栏按钮 */
  function button(label, action, title, cls) {
    return { type: 'button', label, action, title: title || label, cls: cls || '' };
  }

  const BORDER_OPTIONS = [
    { value: 'none', label: '无边框' },
    { value: 'thin', label: '细线边框' },
    { value: 'medium', label: '中线边框' },
    { value: 'thick', label: '粗线边框' }
  ];
  const DECIMAL_OPTIONS = [{ value: 'auto', label: '默认小数位' }].concat(
    [0, 1, 2, 3, 4, 5, 6, 7, 8].map(n => ({ value: String(n), label: n + ' 位小数' }))
  );

  /** 把一组控件渲染到容器内 */
  function appendItems(box, items, closePanels) {
    items.forEach(item => {
      if (item.type === 'sep') {
        const sep = document.createElement('span');
        sep.className = 'tool-quick-sep';
        box.appendChild(sep);
        return;
      }
      if (item.type === 'hint') {
        const hint = document.createElement('span');
        hint.id = item.id;
        hint.className = 'tool-hint';
        hint.textContent = item.text;
        box.appendChild(hint);
        return;
      }
      if (item.type === 'button' || item.type === 'toggle') {
        const btn = document.createElement('button');
        if (item.id) btn.id = item.id;
        btn.className = 'tool-btn ' + (item.cls || '');
        btn.textContent = item.label;
        btn.title = item.title || item.label;
        btn.addEventListener('click', () => {
          item.action();
          if (closePanels) closePanels();
        });
        box.appendChild(btn);
      } else if (item.type === 'select') {
        const wrap = document.createElement('label');
        wrap.className = 'tool-select-wrap';
        if (item.prefix) {
          const cap = document.createElement('span');
          cap.className = 'tool-hint';
          cap.textContent = item.prefix;
          wrap.appendChild(cap);
        }
        const sel = document.createElement('select');
        sel.id = item.id;
        sel.className = 'tool-select ' + (item.cls || '');
        item.options.forEach(opt => {
          const o = document.createElement('option');
          o.value = opt.value;
          o.textContent = opt.label;
          sel.appendChild(o);
        });
        sel.addEventListener('change', e => item.action(e.target.value));
        wrap.appendChild(sel);
        box.appendChild(wrap);
      } else if (item.type === 'color') {
        const wrap = document.createElement('label');
        wrap.className = 'color-btn';
        wrap.title = item.title || item.label;
        const bar = document.createElement('span');
        bar.className = 'color-bar';
        bar.style.background = item.value;
        const input = document.createElement('input');
        input.type = 'color';
        input.id = item.id;
        input.value = item.value;
        input.addEventListener('input', e => {
          bar.style.background = e.target.value;
          item.action(e.target.value);
        });
        wrap.appendChild(bar);
        wrap.appendChild(input);
        box.appendChild(wrap);
      }
    });
  }

  /**
   * 工具栏：第一排为高频快捷操作，第二排为“大名称”分类入口。
   * 相近功能收进同一个大名称里，点击展开，界面不再铺满按钮。
   */
  function buildToolBar(actions) {
    const host = document.getElementById('tool-bar');
    host.innerHTML = '';

    const quick = document.createElement('div');
    quick.className = 'tool-quick';
    appendItems(quick, [
      button('新建', actions.newFile, '新建工作簿 (Ctrl+N)'),
      button('打开', actions.openFile, '打开本地 xlsx / csv (Ctrl+O)'),
      button('保存', actions.saveFile, '保存到本地 (Ctrl+S)'),
      { type: 'sep' },
      button('← 后退', actions.undo, '后退一步：撤销上一步操作 (Ctrl+Z)', 'nav-btn'),
      button('前进 →', actions.redo, '前进一步：重做 (Ctrl+Y)', 'nav-btn'),
      { type: 'sep' },
      { type: 'toggle', id: 'tb-painter', label: '格式刷', action: actions.startFormatPainter,
        title: '先选中源单元格，点格式刷，再框选目标区域即可复制格式' },
      { type: 'toggle', id: 'tb-merge', label: '合并及居中', action: actions.mergeCells,
        title: '把选区合并为一个单元格并居中' },
      button('拆分单元格', actions.unmergeCells, '拆分当前单元格所在的合并区域'),
      { type: 'sep' },
      button('小数位 +', actions.increaseDecimals, '增加一位小数（最多 8 位）'),
      button('小数位 −', actions.decreaseDecimals, '减少一位小数（最少 0 位）'),
      { type: 'hint', id: 'tb-decimals-info', text: '默认小数位' },
      { type: 'select', id: 'tb-border-width', options: BORDER_OPTIONS,
        prefix: '边框', action: actions.setBorderWidth, cls: 'border-width' },
      { type: 'sep' },
      button('单元格设置', actions.openCellSettings, '一次配置字体 / 对齐 / 数字 / 边框 / 小数位')
    ]);
    host.appendChild(quick);

    const categories = [
      {
        label: '文件', note: '工作簿与本地文件',
        items: [
          button('另存为…', actions.saveAs, '另存为新文件 (Ctrl+Shift+S)'),
          button('导出 CSV…', actions.exportCSV, '导出当前工作表为 CSV'),
          button('打开工作区', actions.openWorkspace, '打开默认工作区文件夹'),
          button('退出', actions.quit, '退出程序（未保存时先询问）')
        ]
      },
      {
        label: '编辑', note: '复制粘贴、查找与选区',
        items: [
          button('剪切', actions.cut, '剪切 (Ctrl+X)'),
          button('复制', actions.copy, '复制 (Ctrl+C)'),
          button('粘贴', actions.paste, '粘贴 (Ctrl+V)'),
          button('清除内容', actions.clear, '清除选区内容 (Delete)'),
          button('查找与替换…', actions.openFind, '查找与替换 (Ctrl+F)'),
          button('全选', actions.selectAll, '选中数据区域 (Ctrl+A)')
        ]
      },
      {
        label: '格式', note: '字体、颜色、对齐、数字格式与边框线型',
        items: [
          { type: 'select', id: 'tb-font', options: FONT_LIST, action: actions.setFont, cls: 'font' },
          { type: 'select', id: 'tb-size', options: SIZE_LIST.map(x => ({ value: String(x), label: String(x) })), action: actions.setSize, cls: 'size' },
          { type: 'toggle', id: 'tb-bold', label: 'B', action: actions.toggleBold, cls: 'text-bold', title: '加粗 (Ctrl+B)' },
          { type: 'toggle', id: 'tb-italic', label: 'I', action: actions.toggleItalic, cls: 'text-italic', title: '倾斜 (Ctrl+I)' },
          { type: 'toggle', id: 'tb-underline', label: 'U', action: actions.toggleUnderline, cls: 'text-underline', title: '下划线 (Ctrl+U)' },
          { type: 'color', id: 'tb-color', label: '字体颜色', value: '#1f2733', action: actions.setColor, title: '字体颜色' },
          { type: 'color', id: 'tb-bg', label: '填充颜色', value: '#ffffff', action: actions.setBg, title: '单元格填充颜色' },
          { type: 'toggle', id: 'tb-align-left', label: '左', action: () => actions.setAlign('left'), title: '左对齐' },
          { type: 'toggle', id: 'tb-align-center', label: '中', action: () => actions.setAlign('center'), title: '水平居中' },
          { type: 'toggle', id: 'tb-align-right', label: '右', action: () => actions.setAlign('right'), title: '右对齐' },
          { type: 'toggle', id: 'tb-valign-top', label: '上', action: () => actions.setVAlign('top'), title: '顶端对齐' },
          { type: 'toggle', id: 'tb-valign-middle', label: '垂中', action: () => actions.setVAlign('middle'), title: '垂直居中' },
          { type: 'toggle', id: 'tb-valign-bottom', label: '下', action: () => actions.setVAlign('bottom'), title: '底端对齐' },
          { type: 'toggle', id: 'tb-fmt-general', label: '常规', action: () => actions.setFormat('general') },
          { type: 'toggle', id: 'tb-fmt-number', label: '数字', action: () => actions.setFormat('number') },
          { type: 'toggle', id: 'tb-fmt-percent', label: '百分比', action: () => actions.setFormat('percent') },
          { type: 'toggle', id: 'tb-fmt-currency', label: '货币', action: () => actions.setFormat('currency') },
          { type: 'select', id: 'tb-decimals', options: DECIMAL_OPTIONS, prefix: '小数位', action: actions.setDecimals },
          button('恢复默认格式', actions.resetStyle, '把选区样式恢复为默认值')
        ]
      },
      {
        label: '数据', note: '行列、排序筛选与自动生成',
        items: [
          button('插入行', actions.insertRow, '在当前行上方插入'),
          button('插入列', actions.insertCol, '在当前列左侧插入'),
          button('删行', actions.deleteRow, '删除当前行'),
          button('删列', actions.deleteCol, '删除当前列'),
          button('升序', actions.sortAsc, '按当前列升序排序'),
          button('降序', actions.sortDesc, '按当前列降序排序'),
          { type: 'toggle', id: 'tb-filter', label: '筛选', action: actions.toggleFilter, title: '开启 / 关闭筛选' },
          button('生成表格', actions.openTableGenerator, '按模板自动生成示例数据'),
          button('生成图表', actions.openChart, '按选区生成柱状 / 折线 / 饼图'),
          button('函数向导', actions.openFunctionWizard, '查看并插入内置函数')
        ]
      },
      {
        label: '转换输出', note: '格式转换、打印与 PDF',
        items: [
          button('格式转换', actions.openConverter, 'xlsx / csv / json / txt 互转'),
          button('PDF互转', actions.openPdfConvert, 'PDF 与文本 / 表格 / 图片互转'),
          button('PDF查看', actions.openPdfViewer, '查看本地 PDF 并提取文本'),
          button('打印设置', actions.openPrintSettings, '纸张尺寸与打印方向'),
          button('打印…', actions.printSheet, '打印当前工作簿 (Ctrl+P)'),
          button('导出PDF', actions.exportPdf, '导出为 PDF 文件')
        ]
      },
      {
        label: '工具', note: '绘图、文档与保护',
        items: [
          button('绘图板', actions.openDraw, '简易绘图并保存为图片'),
          button('工作表保护', actions.toggleProtection, '设置或解除当前工作表保护'),
          button('幻灯片', actions.openSlides, '幻灯片编辑与放映'),
          button('Word 文档', actions.openWord, 'Word 文档编辑与转换'),
          button('密码锁', actions.openLockSetting, '设置 / 移除访问密码'),
          button('AI 接口（预留）', actions.aiPlaceholder, '接口占位，默认不联网'),
          button('使用说明', actions.showHelp, '查看操作说明'),
          button('关于', actions.showAbout, '关于本程序')
        ]
      }
    ];

    const cats = document.createElement('div');
    cats.className = 'tool-categories';
    const closePanels = () => {
      cats.querySelectorAll('.tool-cat-panel').forEach(p => p.classList.add('hidden'));
      cats.querySelectorAll('.tool-cat-trigger').forEach(t => t.classList.remove('open'));
    };

    categories.forEach(cat => {
      const wrap = document.createElement('div');
      wrap.className = 'tool-category';
      const trigger = document.createElement('button');
      trigger.className = 'tool-cat-trigger';
      trigger.innerHTML = '<span>' + cat.label + '</span><i>▾</i>';
      const panel = document.createElement('div');
      panel.className = 'tool-cat-panel hidden';
      const note = document.createElement('div');
      note.className = 'tool-cat-note';
      note.textContent = cat.note;
      panel.appendChild(note);
      appendItems(panel, cat.items, closePanels);
      wrap.appendChild(trigger);
      wrap.appendChild(panel);
      cats.appendChild(wrap);

      trigger.addEventListener('click', e => {
        e.stopPropagation();
        const willOpen = panel.classList.contains('hidden');
        closePanels();
        if (willOpen) {
          panel.classList.remove('hidden');
          trigger.classList.add('open');
        }
      });
    });
    host.appendChild(cats);

    document.addEventListener('click', e => {
      if (!e.target.closest || !e.target.closest('.tool-category')) closePanels();
    });
  }

  /** 菜单栏结构定义 */
  function buildMenuBar(actions) {
    const host = document.getElementById('menu-bar');
    host.innerHTML = '';

    // 六个大名称：相近的功能全部归入同一个大类
    const menus = [
      {
        label: '文件',
        items: [
          { label: '新建工作簿', shortcut: 'Ctrl+N', action: actions.newFile },
          { label: '打开本地文件…', shortcut: 'Ctrl+O', action: actions.openFile },
          { sep: true },
          { label: '保存', shortcut: 'Ctrl+S', action: actions.saveFile },
          { label: '另存为…', shortcut: 'Ctrl+Shift+S', action: actions.saveAs },
          { label: '导出 CSV…', action: actions.exportCSV },
          { sep: true },
          { label: '打印设置（纸张 / 方向）…', action: actions.openPrintSettings },
          { label: '打印…', shortcut: 'Ctrl+P', action: actions.printSheet },
          { label: '导出为 PDF…', action: actions.exportPdf },
          { label: '格式转换…', action: actions.openConverter },
          { label: 'PDF 格式互转…', action: actions.openPdfConvert },
          { label: 'PDF 文件查看…', action: actions.openPdfViewer },
          { sep: true },
          { label: '打开工作区文件夹', action: actions.openWorkspace },
          { label: '退出', action: actions.quit }
        ]
      },
      {
        label: '编辑',
        items: [
          { label: '← 后退（撤销）', shortcut: 'Ctrl+Z', action: actions.undo },
          { label: '前进 →（重做）', shortcut: 'Ctrl+Y', action: actions.redo },
          { sep: true },
          { label: '格式刷（复制格式）', action: actions.startFormatPainter },
          { sep: true },
          { label: '剪切', shortcut: 'Ctrl+X', action: actions.cut },
          { label: '复制', shortcut: 'Ctrl+C', action: actions.copy },
          { label: '粘贴', shortcut: 'Ctrl+V', action: actions.paste },
          { label: '清除内容', shortcut: 'Delete', action: actions.clear },
          { sep: true },
          { label: '查找与替换…', shortcut: 'Ctrl+F', action: actions.openFind },
          { label: '全选', shortcut: 'Ctrl+A', action: actions.selectAll }
        ]
      },
      {
        label: '格式',
        items: [
          { label: '单元格设置…', action: actions.openCellSettings },
          { sep: true },
          { label: '常规', action: () => actions.setFormat('general') },
          { label: '数字', action: () => actions.setFormat('number') },
          { label: '百分比', action: () => actions.setFormat('percent') },
          { label: '货币（¥）', action: () => actions.setFormat('currency') },
          { sep: true },
          { label: '增加小数位', action: actions.increaseDecimals },
          { label: '减少小数位', action: actions.decreaseDecimals },
          { label: '指定小数位数…', action: actions.chooseDecimals },
          { sep: true },
          { label: '无边框', action: () => actions.setBorderWidth('none') },
          { label: '细线边框', action: () => actions.setBorderWidth('thin') },
          { label: '中线边框', action: () => actions.setBorderWidth('medium') },
          { label: '粗线边框', action: () => actions.setBorderWidth('thick') },
          { sep: true },
          { label: '合并及居中', action: actions.mergeCells },
          { label: '拆分单元格', action: actions.unmergeCells },
          { label: '恢复默认格式', action: actions.resetStyle },
          { sep: true },
          { label: '加粗', shortcut: 'Ctrl+B', action: actions.toggleBold },
          { label: '倾斜', shortcut: 'Ctrl+I', action: actions.toggleItalic },
          { label: '下划线', shortcut: 'Ctrl+U', action: actions.toggleUnderline }
        ]
      },
      {
        label: '数据',
        items: [
          { label: '插入行', action: actions.insertRow },
          { label: '插入列', action: actions.insertCol },
          { label: '删除行', action: actions.deleteRow },
          { label: '删除列', action: actions.deleteCol },
          { sep: true },
          { label: '升序排序', action: actions.sortAsc },
          { label: '降序排序', action: actions.sortDesc },
          { label: '筛选', action: actions.toggleFilter },
          { sep: true },
          { label: '自动生成表格…', action: actions.openTableGenerator },
          { label: '自动生成图表…', action: actions.openChart },
          { label: '函数向导…', action: actions.openFunctionWizard }
        ]
      },
      {
        label: '工具',
        items: [
          { label: '绘图板…', action: actions.openDraw },
          { label: '工作表保护…', action: actions.toggleProtection },
          { label: '幻灯片编辑…', action: actions.openSlides },
          { label: 'Word 文档处理…', action: actions.openWord },
          { sep: true },
          { label: '设置 / 移除密码', action: actions.openLockSetting },
          { label: 'AI 接口（预留）', action: actions.aiPlaceholder }
        ]
      },
      {
        label: '帮助',
        items: [
          { label: '使用说明', action: actions.showHelp },
          { label: '关于', action: actions.showAbout }
        ]
      }
    ];

    let openDropdown = null;

    menus.forEach(menu => {
      const item = document.createElement('div');
      item.className = 'menu-item';

      const trigger = document.createElement('button');
      trigger.className = 'menu-trigger';
      trigger.textContent = menu.label;
      item.appendChild(trigger);

      const dropdown = document.createElement('div');
      dropdown.className = 'menu-dropdown hidden';
      menu.items.forEach(def => {
        if (def.sep) {
          const sep = document.createElement('div');
          sep.className = 'menu-sep';
          dropdown.appendChild(sep);
          return;
        }
        const btn = document.createElement('button');
        btn.innerHTML = '<span>' + def.label + '</span>' +
          (def.shortcut ? '<span class="shortcut">' + def.shortcut + '</span>' : '');
        btn.addEventListener('click', () => {
          closeAll();
          def.action && def.action();
        });
        dropdown.appendChild(btn);
      });
      item.appendChild(dropdown);
      host.appendChild(item);

      trigger.addEventListener('click', e => {
        e.stopPropagation();
        const willOpen = dropdown.classList.contains('hidden');
        closeAll();
        if (willOpen) {
          dropdown.classList.remove('hidden');
          trigger.classList.add('open');
          openDropdown = dropdown;
        }
      });
    });

    function closeAll() {
      document.querySelectorAll('.menu-dropdown').forEach(d => d.classList.add('hidden'));
      document.querySelectorAll('.menu-trigger').forEach(t => t.classList.remove('open'));
      openDropdown = null;
    }

    document.addEventListener('click', closeAll);
  }

  /** 根据当前选中的单元格样式刷新工具栏状态 */
  function setToolbarState(state) {
    const setActive = (id, on) => {
      const el = document.getElementById(id);
      if (el) el.classList.toggle('active', !!on);
    };
    setActive('tb-bold', state.bold);
    setActive('tb-italic', state.italic);
    setActive('tb-underline', state.underline);
    setActive('tb-align-left', state.align === 'left');
    setActive('tb-align-center', state.align === 'center');
    setActive('tb-align-right', state.align === 'right');
    setActive('tb-valign-top', state.valign === 'top');
    setActive('tb-valign-middle', state.valign === 'middle');
    setActive('tb-valign-bottom', state.valign === 'bottom');
    setActive('tb-border', state.border);
    setActive('tb-fmt-general', state.fmt === 'general');
    setActive('tb-fmt-number', state.fmt === 'number');
    setActive('tb-fmt-percent', state.fmt === 'percent');
    setActive('tb-fmt-currency', state.fmt === 'currency');
    setActive('tb-filter', state.filter);

    // 新增：格式刷 / 合并状态、边框线型、小数位数
    const painterBtn = document.getElementById('tb-painter');
    if (painterBtn) painterBtn.classList.toggle('painter-active', !!state.painter);
    const mergeBtn = document.getElementById('tb-merge');
    if (mergeBtn) mergeBtn.classList.toggle('merge-active', !!state.merged);

    const widths = global.SheetModel ? global.SheetModel.BORDER_WIDTHS : ['thin', 'medium', 'thick'];
    const borderSel = document.getElementById('tb-border-width');
    if (borderSel) {
      borderSel.value = state.border
        ? (widths.indexOf(state.borderWidth) >= 0 ? state.borderWidth : 'thin')
        : 'none';
    }
    const decSel = document.getElementById('tb-decimals');
    if (decSel) {
      decSel.value = (state.decimals === null || state.decimals === undefined)
        ? 'auto' : String(state.decimals);
    }
    const decInfo = document.getElementById('tb-decimals-info');
    if (decInfo) {
      decInfo.textContent = (state.decimals === null || state.decimals === undefined)
        ? '默认小数位' : '固定 ' + state.decimals + ' 位小数';
    }

    const font = document.getElementById('tb-font');
    if (font && state.font) font.value = state.font;
    const size = document.getElementById('tb-size');
    if (size && state.size) size.value = String(state.size);
    const color = document.getElementById('tb-color');
    if (color && state.color) color.value = state.color;
    const bg = document.getElementById('tb-bg');
    if (bg && state.bg) bg.value = state.bg;
  }

  /** 通用弹窗 */
  function showModal(options) {
    const root = document.getElementById('modal-root');
    root.innerHTML = '';

    const mask = document.createElement('div');
    mask.className = 'modal-mask';
    const card = document.createElement('div');
    card.className = 'modal-card';

    const title = document.createElement('h3');
    title.textContent = options.title || '提示';
    card.appendChild(title);

    const fields = options.fields || [];
    const inputs = {};
    fields.forEach(field => {
      const label = document.createElement('label');
      label.textContent = field.label;
      card.appendChild(label);

      let input;
      if (Array.isArray(field.options)) {
        input = document.createElement('select');
        input.className = 'modal-select';
        field.options.forEach(opt => {
          const o = document.createElement('option');
          o.value = opt.value;
          o.textContent = opt.label;
          input.appendChild(o);
        });
        input.value = (field.value !== undefined && field.value !== null)
          ? String(field.value) : String(field.options[0].value);
      } else {
        input = document.createElement('input');
        input.type = field.type || 'text';
        input.value = field.value || '';
        input.placeholder = field.placeholder || '';
        if (field.type === 'password') input.autocomplete = 'off';
      }
      card.appendChild(input);
      inputs[field.key] = input;
    });

    if (options.note) {
      const note = document.createElement('div');
      note.className = 'modal-note';
      note.textContent = options.note;
      card.appendChild(note);
    }

    const error = document.createElement('div');
    error.className = 'modal-error';
    card.appendChild(error);

    const actions = document.createElement('div');
    actions.className = 'modal-actions';

    const cancel = document.createElement('button');
    cancel.textContent = options.cancelText || '取消';
    cancel.addEventListener('click', () => {
      root.innerHTML = '';
      options.onCancel && options.onCancel();
    });
    actions.appendChild(cancel);

    const ok = document.createElement('button');
    ok.className = 'primary';
    ok.textContent = options.okText || '确定';
    ok.addEventListener('click', () => {
      const values = {};
      Object.keys(inputs).forEach(k => { values[k] = inputs[k].value; });
      const result = options.onOk ? options.onOk(values, error) : true;
      if (result !== false) root.innerHTML = '';
    });
    actions.appendChild(ok);
    card.appendChild(actions);

    mask.appendChild(card);
    root.appendChild(mask);

    const firstInput = card.querySelector('input');
    if (firstInput) firstInput.focus();
    return { inputs, close: () => { root.innerHTML = ''; } };
  }

  /** 简易确认框 */
  function confirm(title, message, onOk) {
    showModal({
      title,
      fields: [],
      note: message,
      okText: '确定',
      onOk: () => { onOk && onOk(); return true; }
    });
  }

  /** 筛选下拉面板 */
  function showFilterPopup(col, uniqueValues, allowed, anchor, onApply) {
    document.querySelectorAll('.filter-popup').forEach(x => x.remove());

    const popup = document.createElement('div');
    popup.className = 'filter-popup';
    const rect = anchor.getBoundingClientRect();
    popup.style.left = Math.min(rect.left, window.innerWidth - 215) + 'px';
    popup.style.top = Math.min(rect.bottom + 4, window.innerHeight - 330) + 'px';

    const heading = document.createElement('h4');
    heading.textContent = '筛选第 ' + (col + 1) + ' 列';
    popup.appendChild(heading);

    const checked = new Set(allowed === null ? uniqueValues : allowed);
    const checkboxes = [];

    uniqueValues.forEach(value => {
      const row = document.createElement('label');
      row.className = 'filter-option';
      const box = document.createElement('input');
      box.type = 'checkbox';
      box.checked = checked.has(value);
      const text = document.createElement('span');
      text.textContent = value === '' ? '(空白)' : value;
      row.appendChild(box);
      row.appendChild(text);
      popup.appendChild(row);
      checkboxes.push({ value, box });
    });

    const actions = document.createElement('div');
    actions.className = 'filter-actions';
    const selectAll = document.createElement('button');
    selectAll.textContent = '全选';
    selectAll.addEventListener('click', () => checkboxes.forEach(x => { x.box.checked = true; }));
    const clearAll = document.createElement('button');
    clearAll.textContent = '清空';
    clearAll.addEventListener('click', () => checkboxes.forEach(x => { x.box.checked = false; }));
    actions.appendChild(selectAll);
    actions.appendChild(clearAll);

    const ok = document.createElement('button');
    ok.className = 'primary';
    ok.textContent = '应用';
    ok.addEventListener('click', () => {
      const selected = checkboxes.filter(x => x.box.checked).map(x => x.value);
      popup.remove();
      onApply(selected);
    });
    actions.appendChild(ok);
    popup.appendChild(actions);

    document.body.appendChild(popup);

    // 点击外部关闭
    const closeOnOutside = e => {
      if (!popup.contains(e.target) && e.target !== anchor) {
        popup.remove();
        document.removeEventListener('mousedown', closeOnOutside);
      }
    };
    setTimeout(() => document.addEventListener('mousedown', closeOnOutside), 0);
  }

  /** 工作表标签栏 */
  function renderTabs(workbook, handlers) {
    const list = document.getElementById('tab-list');
    list.innerHTML = '';

    workbook.sheets.forEach((sheet, index) => {
      const tab = document.createElement('button');
      tab.className = 'sheet-tab' + (index === workbook.active ? ' active' : '');
      const name = document.createElement('span');
      name.textContent = sheet.name;
      name.addEventListener('dblclick', e => {
        e.stopPropagation();
        handlers.onRename(index, sheet.name);
      });
      tab.appendChild(name);

      if (workbook.sheets.length > 1) {
        const close = document.createElement('span');
        close.className = 'tab-close';
        close.textContent = '×';
        close.title = '删除工作表';
        close.addEventListener('click', e => {
          e.stopPropagation();
          handlers.onDelete(index);
        });
        tab.appendChild(close);
      }

      tab.addEventListener('click', () => handlers.onSwitch(index));
      list.appendChild(tab);
    });

    document.getElementById('sheet-info').textContent =
      workbook.sheets.length + ' 个工作表';
  }

  function setStatus(message) {
    const el = document.getElementById('status-msg');
    if (el) el.textContent = message;
  }

  function setStats(text) {
    const el = document.getElementById('status-stat');
    if (el) el.textContent = text;
  }

  global.UI = {
    buildToolBar,
    buildMenuBar,
    setToolbarState,
    showModal,
    confirm,
    showFilterPopup,
    renderTabs,
    setStatus,
    setStats,
    DECIMAL_OPTIONS,
    BORDER_OPTIONS
  };

})(window);
