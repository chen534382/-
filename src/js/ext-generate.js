/**
 * ext-generate.js —— 自动生成表格与图表
 * ------------------------------------------------------------
 * 自动生成表格：内置销售、成绩、库存、序列四类模板，写入当前工作表；
 * 自动生成图表：从选区读取数据，生成柱状图 / 折线图 / 饼图（纯 SVG，无第三方图表库），
 * 可保存为 SVG 或 PNG。全部离线完成。
 */

(function (global) {
  'use strict';

  const TEMPLATES = {
    sales: {
      name: '销售记录',
      head: ['日期', '产品', '地区', '数量', '单价', '金额'],
      row: (i) => {
        const month = String((i % 12) + 1).padStart(2, '0');
        const day = String((i % 27) + 1).padStart(2, '0');
        const products = ['笔记本', '鼠标', '键盘', '显示器', '打印机'];
        const areas = ['华东', '华南', '华北', '西南'];
        const qty = (i * 7) % 40 + 3;
        const price = [3999, 89, 159, 1299, 899][i % 5];
        return ['2026-' + month + '-' + day, products[i % 5], areas[i % 4], qty, price, '=D{r}*E{r}'];
      }
    },
    scores: {
      name: '学生成绩',
      head: ['姓名', '语文', '数学', '英语', '总分', '平均分'],
      row: (i) => {
        const names = ['张伟', '李娜', '王强', '刘洋', '陈静', '赵磊', '孙丽', '周杰'];
        const cn = 65 + (i * 13) % 35, ma = 60 + (i * 17) % 40, en = 70 + (i * 11) % 30;
        return [names[i % names.length], cn, ma, en, '=SUM(B{r}:D{r})', '=AVERAGE(B{r}:D{r})'];
      }
    },
    stock: {
      name: '库存台账',
      head: ['编号', '品名', '类别', '入库', '出库', '结存'],
      row: (i) => {
        const goods = ['A4纸', '订书机', '文件夹', '签字笔', '便签本'];
        const inQty = (i * 11) % 80 + 20, outQty = (i * 7) % 45 + 5;
        return ['K' + String(i + 1).padStart(3, '0'), goods[i % goods.length],
          ['办公', '文具', '耗材'][i % 3], inQty, outQty, '=D{r}-E{r}'];
      }
    },
    series: {
      name: '序号与序列',
      head: ['序号', '日期', '随机数', '备注'],
      row: (i) => ['第' + (i + 1) + '项', '2026-' + String((i % 12) + 1).padStart(2, '0') + '-01',
        Math.floor(Math.random() * 1000) / 10, i % 2 ? '示例' : '']
    }
  };

  /** 生成写入单元格的数据（r/c 为相对起点的偏移） */
  function makeCells(templateId, rows, startR, startC) {
    const tpl = TEMPLATES[templateId] || TEMPLATES.sales;
    const cells = [];
    tpl.head.forEach((text, c) => cells.push({ r: startR, c: startC + c, v: text }));
    for (let i = 0; i < rows; i++) {
      const r = startR + 1 + i;
      tpl.row(i).forEach((value, c) => {
        cells.push({ r, c: startC + c, v: String(value).replace(/\{r\}/g, String(r + 1)) });
      });
    }
    return cells;
  }

  /** 从矩阵生成 SVG 图表（可被测试直接调用） */
  function buildSVG(options) {
    const o = options || {};
    const type = o.type || 'bar';
    const labels = (o.labels || []).map(String);
    const series = (o.series || []).filter(s => s && s.values && s.values.length);
    const width = Number(o.width) || 720;
    const height = Number(o.height) || 380;
    const colors = ['#217346', '#2e86c1', '#e67e22', '#8e44ad', '#c0392b', '#16a085'];
    const pad = { l: 58, r: 18, t: 42, b: 62 };
    const plotW = width - pad.l - pad.r;
    const plotH = height - pad.t - pad.b;
    const all = series.reduce((acc, s) => acc.concat(s.values.map(Number).filter(isFinite)), []);
    const max = Math.max(1, all.length ? Math.max.apply(null, all) : 1);
    const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
    const out = [];
    out.push('<svg xmlns="http://www.w3.org/2000/svg" width="' + width + '" height="' + height +
      '" viewBox="0 0 ' + width + ' ' + height + '" font-family="Microsoft YaHei, sans-serif">');
    out.push('<rect width="100%" height="100%" fill="#ffffff"/>');
    out.push('<text x="' + (width / 2) + '" y="26" text-anchor="middle" font-size="16" fill="#1f2733">' +
      esc(o.title || '数据统计图') + '</text>');

    if (type === 'pie') {
      const values = series.length ? series[0].values.map(Number).filter(isFinite) : [];
      const total = values.reduce((a, b) => a + b, 0) || 1;
      const cx = pad.l + plotW / 2, cy = pad.t + plotH / 2;
      const radius = Math.min(plotW, plotH) / 2 - 12;
      let angle = -Math.PI / 2;
      values.forEach((v, i) => {
        const sweep = v / total * Math.PI * 2;
        const x1 = cx + radius * Math.cos(angle), y1 = cy + radius * Math.sin(angle);
        angle += sweep;
        const x2 = cx + radius * Math.cos(angle), y2 = cy + radius * Math.sin(angle);
        const large = sweep > Math.PI ? 1 : 0;
        out.push('<path d="M' + cx + ',' + cy + ' L' + x1 + ',' + y1 + ' A' + radius + ',' + radius +
          ' 0 ' + large + ' 1 ' + x2 + ',' + y2 + ' Z" fill="' + colors[i % colors.length] +
          '" stroke="#fff" stroke-width="1.5"><title>' + esc(labels[i] || ('项' + (i + 1))) + '：' + v +
          '</title></path>');
      });
      out.push('<circle cx="' + cx + '" cy="' + cy + '" r="' + (radius * 0.42) + '" fill="#fff"/>');
      out.push('<text x="' + cx + '" y="' + (cy + 5) + '" text-anchor="middle" font-size="13" fill="#4b5563">合计 ' +
        Math.round(total * 100) / 100 + '</text>');
      values.forEach((v, i) => {
        const y = height - pad.b + 22 + i * 16;
        out.push('<rect x="' + pad.l + '" y="' + (y - 10) + '" width="10" height="10" fill="' +
          colors[i % colors.length] + '"/>');
        out.push('<text x="' + (pad.l + 16) + '" y="' + y + '" font-size="11" fill="#4b5563">' +
          esc(labels[i] || ('项' + (i + 1))) + '：' + v + '</text>');
      });
    } else {
      const baseY = pad.t + plotH;
      for (let i = 0; i <= 4; i++) {
        const y = baseY - plotH * i / 4;
        out.push('<line x1="' + pad.l + '" y1="' + y + '" x2="' + (width - pad.r) + '" y2="' + y +
          '" stroke="#e3e6ec"/>');
        out.push('<text x="' + (pad.l - 8) + '" y="' + (y + 4) + '" text-anchor="end" font-size="11" fill="#6b7280">' +
          Math.round(max * i / 4 * 100) / 100 + '</text>');
      }
      const n = Math.max(labels.length, 1);
      const slot = plotW / n;
      labels.forEach((label, i) => {
        const x = pad.l + slot * i + slot / 2;
        out.push('<text x="' + x + '" y="' + (baseY + 18) + '" text-anchor="middle" font-size="11" fill="#6b7280">' +
          esc(label.length > 7 ? label.slice(0, 6) + '…' : label) + '</text>');
      });
      if (type === 'line') {
        series.forEach((s, si) => {
          const pts = s.values.map((v, i) => {
            const x = pad.l + slot * i + slot / 2;
            const y = baseY - (Number(v) || 0) / max * plotH;
            return x + ',' + y;
          }).join(' ');
          out.push('<polyline points="' + pts + '" fill="none" stroke="' + colors[si % colors.length] +
            '" stroke-width="2.5" stroke-linejoin="round"/>');
          s.values.forEach((v, i) => {
            const x = pad.l + slot * i + slot / 2;
            const y = baseY - (Number(v) || 0) / max * plotH;
            out.push('<circle cx="' + x + '" cy="' + y + '" r="3.5" fill="' + colors[si % colors.length] +
              '"><title>' + esc(s.name || '系列') + ' ' + esc(labels[i] || '') + '：' + v + '</title></circle>');
          });
        });
      } else {
        const count = Math.max(1, series.length);
        const barW = Math.max(6, slot * 0.72 / count);
        series.forEach((s, si) => {
          s.values.forEach((v, i) => {
            const h = (Number(v) || 0) / max * plotH;
            const x = pad.l + slot * i + slot * 0.14 + si * barW;
            out.push('<rect x="' + x + '" y="' + (baseY - h) + '" width="' + barW + '" height="' + h +
              '" fill="' + colors[si % colors.length] + '"><title>' + esc(s.name || '系列') + ' ' +
              esc(labels[i] || '') + '：' + v + '</title></rect>');
          });
        });
      }
      series.forEach((s, si) => {
        const x = pad.l + si * 110;
        out.push('<rect x="' + x + '" y="' + (height - 26) + '" width="10" height="10" fill="' +
          colors[si % colors.length] + '"/>');
        out.push('<text x="' + (x + 15) + '" y="' + (height - 17) + '" font-size="11" fill="#4b5563">' +
          esc(s.name || ('系列' + (si + 1))) + '</text>');
      });
    }
    out.push('</svg>');
    return out.join('');
  }

  /** 从当前选区提取图表数据 */
  function readSelection(ctx) {
    const wb = ctx.getWorkbook();
    const sheet = wb.activeSheet;
    let sel = ctx.getSelection();
    if (!sel || (sel.r2 - sel.r1 < 1 && sel.c2 - sel.c1 < 1)) {
      const range = sheet.dataRange();
      if (range.r2 >= range.r1 && range.c2 >= range.c1) sel = range;
    }
    sel = sel || { r1: 0, c1: 0, r2: 0, c2: 0 };
    const labels = [], series = [];
    const headRow = !!ctx.option('headRow');
    const headCol = !!ctx.option('headCol');
    const startR = sel.r1 + (headRow ? 1 : 0);
    const startC = sel.c1 + (headCol ? 1 : 0);
    for (let c = startC; c <= sel.c2; c++) {
      const name = headRow ? String(ctx.cellText(sel.r1, c) || ('列' + (c + 1))) : '系列' + (c - startC + 1);
      series.push({ name, values: [] });
    }
    for (let r = startR; r <= sel.r2; r++) {
      labels.push(headCol ? String(ctx.cellText(r, sel.c1) || (r + 1)) : String(r - startR + 1));
      series.forEach((s, i) => s.values.push(ctx.cellText(r, startC + i)));
    }
    return { labels, series };
  }

  function openTable(ctx) {
    document.querySelectorAll('.gen-mask').forEach(x => x.remove());
    const root = document.getElementById('extension-root') || document.body;
    const mask = document.createElement('div');
    mask.className = 'ext-mask gen-mask';
    mask.innerHTML =
      '<div class="ext-panel">' +
      '  <div class="ext-head"><h3>自动生成表格</h3><button class="ext-close">关闭</button></div>' +
      '  <label class="ext-field">模板类型</label>' +
      '  <select class="ext-select gen-tpl">' +
      Object.keys(TEMPLATES).map(k => '<option value="' + k + '">' + TEMPLATES[k].name + '</option>').join('') +
      '  </select>' +
      '  <label class="ext-field">数据行数（不含表头）</label>' +
      '  <input class="ext-input gen-rows" type="number" min="1" max="500" value="12">' +
      '  <div class="cs-checks"><label><input type="checkbox" class="gen-overwrite"> 允许覆盖已有内容</label></div>' +
      '  <div class="ext-note">从当前活动单元格开始写入。<b>金额、总分、结存</b>等列使用公式，可直接查看公式引擎计算结果。</div>' +
      '  <div class="ext-actions"><button class="ext-btn primary gen-run">生成表格</button></div>' +
      '</div>';
    root.appendChild(mask);
    const q = s => mask.querySelector(s);
    q('.ext-close').onclick = () => mask.remove();
    mask.onclick = e => { if (e.target === mask) mask.remove(); };
    q('.gen-run').onclick = () => {
      if (!ctx.canEdit()) { ctx.status('工作表已保护，无法写入数据'); return; }
      const rows = Math.max(1, Math.min(500, Number(q('.gen-rows').value) || 12));
      const active = ctx.getActive();
      const cells = makeCells(q('.gen-tpl').value, rows, active.r, active.c);
      if (!q('.gen-overwrite').checked) {
        const conflict = cells.find(cell => String(ctx.cellText(cell.r, cell.c) || '') !== '');
        if (conflict) { ctx.status('目标区域已有内容，请勾选“允许覆盖已有内容”'); return; }
      }
      ctx.applyCells(cells);
      ctx.status('已生成 ' + rows + ' 行示例数据');
      mask.remove();
    };
  }

  function openChart(ctx) {
    document.querySelectorAll('.chart-mask').forEach(x => x.remove());
    const root = document.getElementById('extension-root') || document.body;
    const mask = document.createElement('div');
    mask.className = 'ext-mask chart-mask';
    mask.innerHTML =
      '<div class="ext-panel ext-panel-wide">' +
      '  <div class="ext-head"><h3>自动生成图表</h3><button class="ext-close">关闭</button></div>' +
      '  <div class="ext-toolrow">' +
      '    <label class="ext-inline">图表类型<select class="ext-select chart-type" style="width:110px">' +
      '      <option value="bar">柱状图</option><option value="line">折线图</option><option value="pie">饼图</option>' +
      '    </select></label>' +
      '    <label class="ext-inline"><input type="checkbox" class="chart-headrow" checked> 首行为系列名</label>' +
      '    <label class="ext-inline"><input type="checkbox" class="chart-headcol" checked> 首列为分类名</label>' +
      '    <button class="ext-btn chart-refresh">刷新预览</button>' +
      '  </div>' +
      '  <div class="ext-toolrow"><input class="ext-input chart-title" value="数据统计图" style="max-width:280px"></div>' +
      '  <div class="chart-preview" style="border:1px solid var(--border);border-radius:6px;overflow:auto;min-height:200px"></div>' +
      '  <div class="ext-note chart-note">未选择多单元格区域时，自动使用当前工作表的数据区域。</div>' +
      '  <div class="ext-actions">' +
      '    <button class="ext-btn chart-svg">保存 SVG</button>' +
      '    <button class="ext-btn primary chart-png">保存 PNG</button>' +
      '  </div>' +
      '</div>';
    root.appendChild(mask);
    const q = s => mask.querySelector(s);
    q('.ext-close').onclick = () => mask.remove();
    mask.onclick = e => { if (e.target === mask) mask.remove(); };

    let currentSVG = '';
    function preview() {
      const data = readSelection({
        getWorkbook: ctx.getWorkbook,
        getSelection: ctx.getSelection,
        option: key => q('.chart-' + (key === 'headRow' ? 'headrow' : 'headcol')).checked,
        cellText: ctx.cellText
      });
      currentSVG = buildSVG({
        type: q('.chart-type').value,
        title: q('.chart-title').value || '数据统计图',
        labels: data.labels,
        series: data.series
      });
      q('.chart-preview').innerHTML = currentSVG;
      const points = data.labels.length;
      q('.chart-note').textContent = '已读取 ' + points + ' 个分类、' + data.series.length +
        ' 个数据系列；未选择多单元格区域时自动使用当前工作表的数据区域。';
    }
    q('.chart-refresh').onclick = preview;
    q('.chart-type').onchange = preview;
    q('.chart-title').oninput = preview;
    q('.chart-headrow').onchange = preview;
    q('.chart-headcol').onchange = preview;
    preview();

    async function saveAs(ext) {
      if (!currentSVG) return;
      if (!global.api) { ctx.status('保存文件请在桌面程序中使用'); return; }
      const out = await global.api.saveDialog({
        title: '保存图表',
        defaultPath: '图表.' + ext,
        filters: [{ name: ext.toUpperCase() + ' 图片', extensions: [ext] }]
      });
      if (!out || out.canceled) return;
      try {
        if (ext === 'svg') {
          await global.FileIO.saveText(out.filePath, currentSVG);
        } else {
          const img = new Image();
          const url = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(currentSVG);
          await new Promise((resolve, reject) => {
            img.onload = resolve; img.onerror = () => reject(new Error('SVG 渲染失败'));
            img.src = url;
          });
          const canvas = document.createElement('canvas');
          canvas.width = img.width || 720; canvas.height = img.height || 380;
          canvas.getContext('2d').drawImage(img, 0, 0);
          const res = await global.api.writeFile(out.filePath, canvas.toDataURL('image/png').split(',')[1]);
          if (res && res.ok === false) throw new Error(res.error || '写入失败');
        }
        ctx.status('图表已保存：' + out.filePath);
      } catch (err) {
        ctx.status('保存失败：' + err.message);
      }
    }
    q('.chart-svg').onclick = () => saveAs('svg');
    q('.chart-png').onclick = () => saveAs('png');
  }

  global.ExtGenerate = { TEMPLATES, makeCells, buildSVG, openTable, openChart };

})(window);
