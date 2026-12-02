/**
 * ext-context.js —— 单元格右键菜单与单元格设置面板
 * ------------------------------------------------------------
 * 右键单元格时：若已在选区内则保留选区，否则先选中该单元格。
 * 菜单项由 app.js 注入，本模块只负责渲染、定位与事件转发。
 * “单元格设置”可一次性配置字体、字号、字形、颜色、对齐、边框与数字格式。
 */

(function (global) {
  'use strict';

  const FONTS = [
    { value: 'Microsoft YaHei', label: '微软雅黑' },
    { value: 'SimSun', label: '宋体' },
    { value: 'SimHei', label: '黑体' },
    { value: 'KaiTi', label: '楷体' },
    { value: 'FangSong', label: '仿宋' },
    { value: 'DengXian', label: '等线' },
    { value: 'Arial', label: 'Arial（西文）' },
    { value: 'Consolas', label: 'Consolas（等宽）' }
  ];

  let menuEl = null;

  function closeMenu() {
    if (menuEl) menuEl.remove();
    menuEl = null;
  }

  /** 通用右键菜单；items: {label, hint, danger, disabled, sep, action} */
  function showMenu(x, y, items) {
    closeMenu();
    const menu = document.createElement('div');
    menu.className = 'ctx-menu';

    items.forEach(item => {
      if (item.group) {
        const title = document.createElement('div');
        title.className = 'ctx-title';
        title.textContent = item.group;
        menu.appendChild(title);
        return;
      }
      if (item.sep) {
        const sep = document.createElement('div');
        sep.className = 'ctx-sep';
        menu.appendChild(sep);
        return;
      }
      const btn = document.createElement('button');
      btn.className = 'ctx-item' + (item.danger ? ' danger' : '');
      btn.disabled = !!item.disabled;
      const label = document.createElement('span');
      label.textContent = item.label;
      btn.appendChild(label);
      if (item.hint) {
        const hint = document.createElement('em');
        hint.textContent = item.hint;
        btn.appendChild(hint);
      }
      btn.addEventListener('click', e => {
        e.stopPropagation();
        closeMenu();
        if (!item.disabled && item.action) item.action();
      });
      menu.appendChild(btn);
    });

    document.body.appendChild(menu);
    menuEl = menu;
    // 先插入后测量，保证靠近屏幕边缘时自动翻转
    const rect = menu.getBoundingClientRect();
    const left = Math.max(4, Math.min(x, window.innerWidth - rect.width - 6));
    const top = Math.max(4, Math.min(y, window.innerHeight - rect.height - 6));
    menu.style.left = left + 'px';
    menu.style.top = top + 'px';

    document.addEventListener('mousedown', onOutside, true);
    document.addEventListener('keydown', onKey, true);

    function onOutside(e) {
      if (menuEl && !menuEl.contains(e.target)) {
        closeMenu();
        document.removeEventListener('mousedown', onOutside, true);
        document.removeEventListener('keydown', onKey, true);
      }
    }
    function onKey(e) {
      if (e.key === 'Escape') {
        closeMenu();
        document.removeEventListener('mousedown', onOutside, true);
        document.removeEventListener('keydown', onKey, true);
      }
    }
  }

  /** 单元格设置面板
   *  ctx: {
   *    style: () => 当前单元格样式,
   *    selectionSize: () => 选区单元格数,
   *    apply: (patch) => 应用到选区,
   *    status: (msg) => 状态栏提示
   *  }
   */
  function openCellSettings(ctx) {
    closeMenu();
    document.querySelectorAll('.cell-settings-mask').forEach(x => x.remove());

    const s = Object.assign({
      font: 'Microsoft YaHei', size: 11, color: '#1f2733', bg: '#ffffff',
      bold: false, italic: false, underline: false, border: false,
      borderWidth: 'thin', align: 'left', valign: 'middle',
      fmt: 'general', decimals: null
    }, ctx.style() || {});
    const decimalOptions = [{ value: 'auto', label: '跟随格式（默认两位）' }].concat(
      [0, 1, 2, 3, 4, 5, 6, 7, 8].map(n => ({ value: String(n), label: n + ' 位小数' }))
    );

    const root = document.getElementById('extension-root') || document.body;
    const mask = document.createElement('div');
    mask.className = 'ext-mask cell-settings-mask';
    mask.innerHTML =
      '<div class="ext-panel cell-settings-panel">' +
      '  <div class="ext-head"><h3>单元格设置</h3><button class="ext-close">关闭</button></div>' +
      '  <div class="cs-grid">' +
      '    <label>字体<select class="ext-select cs-font">' + FONTS.map(f =>
        '<option value="' + f.value + '">' + f.label + '</option>').join('') + '</select></label>' +
      '    <label>字号<select class="ext-select cs-size">' +
      [9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36].map(n =>
        '<option value="' + n + '">' + n + '</option>').join('') + '</select></label>' +
      '    <label>字体颜色<input type="color" class="cs-color" value="' + s.color + '"></label>' +
      '    <label>填充颜色<input type="color" class="cs-bg" value="' + s.bg + '"></label>' +
      '    <label>水平对齐<select class="ext-select cs-align">' +
      '<option value="left">左对齐</option><option value="center">居中</option><option value="right">右对齐</option>' +
      '</select></label>' +
      '    <label>垂直对齐<select class="ext-select cs-valign">' +
      '<option value="top">顶端</option><option value="middle">居中</option><option value="bottom">底端</option>' +
      '</select></label>' +
      '    <label>数字格式<select class="ext-select cs-fmt">' +
      '<option value="general">常规</option><option value="number">数字（两位小数）</option>' +
      '<option value="percent">百分比</option><option value="currency">货币（¥）</option>' +
      '</select></label>' +
      '    <label>小数位数<select class="ext-select cs-decimals">' +
      decimalOptions.map(o => '<option value="' + o.value + '">' + o.label + '</option>').join('') +
      '</select></label>' +
      '    <label>边框线型<select class="ext-select cs-border-width">' +
      '<option value="none">无边框</option><option value="thin">细线</option>' +
      '<option value="medium">中线</option><option value="thick">粗线</option>' +
      '</select></label>' +
      '  </div>' +
      '  <div class="cs-checks">' +
      '    <label><input type="checkbox" class="cs-bold"> 加粗</label>' +
      '    <label><input type="checkbox" class="cs-italic"> 倾斜</label>' +
      '    <label><input type="checkbox" class="cs-underline"> 下划线</label>' +
      '  </div>' +
      '  <div class="ext-note">设置将应用到当前选区（共 <b class="cs-count">1</b> 个单元格），不影响单元格中的数据。</div>' +
      '  <div class="ext-actions">' +
      '    <button class="ext-btn cs-reset">恢复默认</button>' +
      '    <button class="ext-btn primary cs-apply">应用到选区</button>' +
      '  </div>' +
      '</div>';
    root.appendChild(mask);

    const q = sel => mask.querySelector(sel);
    q('.cs-font').value = s.font;
    q('.cs-size').value = String(s.size);
    q('.cs-align').value = s.align || 'left';
    q('.cs-valign').value = s.valign || 'middle';
    q('.cs-fmt').value = s.fmt || 'general';
    q('.cs-decimals').value = (s.decimals === null || s.decimals === undefined)
      ? 'auto' : String(s.decimals);
    q('.cs-border-width').value = s.border
      ? (['thin', 'medium', 'thick'].indexOf(s.borderWidth) >= 0 ? s.borderWidth : 'thin')
      : 'none';
    q('.cs-bold').checked = !!s.bold;
    q('.cs-italic').checked = !!s.italic;
    q('.cs-underline').checked = !!s.underline;
    q('.cs-count').textContent = String(ctx.selectionSize ? ctx.selectionSize() : 1);

    q('.ext-close').onclick = () => mask.remove();
    mask.onclick = e => { if (e.target === mask) mask.remove(); };
    q('.cs-reset').onclick = () => {
      q('.cs-font').value = 'Microsoft YaHei';
      q('.cs-size').value = '11';
      q('.cs-color').value = '#1f2733';
      q('.cs-bg').value = '#ffffff';
      q('.cs-align').value = 'left';
      q('.cs-valign').value = 'middle';
      q('.cs-fmt').value = 'general';
      q('.cs-decimals').value = 'auto';
      q('.cs-border-width').value = 'none';
      ['.cs-bold', '.cs-italic', '.cs-underline'].forEach(k => { q(k).checked = false; });
    };
    q('.cs-apply').onclick = () => {
      const bw = q('.cs-border-width').value;
      const patch = {
        font: q('.cs-font').value,
        size: Number(q('.cs-size').value),
        color: q('.cs-color').value,
        bg: q('.cs-bg').value,
        align: q('.cs-align').value,
        valign: q('.cs-valign').value,
        fmt: q('.cs-fmt').value,
        decimals: q('.cs-decimals').value === 'auto' ? null : Number(q('.cs-decimals').value),
        border: bw !== 'none',
        borderWidth: bw === 'none' ? 'thin' : bw,
        bold: q('.cs-bold').checked,
        italic: q('.cs-italic').checked,
        underline: q('.cs-underline').checked
      };
      ctx.apply(patch);
      mask.remove();
      ctx.status && ctx.status('已应用单元格设置');
    };
    q('.cs-font').focus();
  }

  global.ExtContext = { showMenu, openCellSettings, closeMenu };

})(window);
