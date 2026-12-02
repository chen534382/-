/**
 * ext-draw.js —— 轻量绘图板
 * ------------------------------------------------------------
 * 纯 Canvas 实现，无第三方绘图库、无网络请求。
 * 支持画笔、橡皮、直线、矩形、圆、颜色/线宽、撤销、保存 PNG。
 */

(function (global) {
  'use strict';

  const TOOLS = [
    { id: 'pencil', label: '画笔' },
    { id: 'eraser', label: '橡皮' },
    { id: 'line', label: '直线' },
    { id: 'rect', label: '矩形' },
    { id: 'circle', label: '圆形' }
  ];
  const COLORS = ['#1f2733', '#c0392b', '#217346', '#2b6cb0', '#b7791f', '#ffffff'];

  function openDraw() {
    const root = document.getElementById('extension-root') || document.body;
    const mask = document.createElement('div');
    mask.className = 'ext-mask';
    mask.innerHTML =
      '<div class="ext-panel ext-panel-wide">' +
      '  <div class="ext-head"><h3>绘图板</h3><button class="ext-close">关闭</button></div>' +
      '  <div class="ext-toolrow">' +
      TOOLS.map((t, i) => '<button class="ext-btn ext-tool' + (i === 0 ? ' active' : '') + '" data-tool="' + t.id + '">' + t.label + '</button>').join('') +
      '    <span class="ext-sep"></span>' +
      '    <label class="ext-inline">颜色 <input type="color" class="ext-color" value="#1f2733"></label>' +
      '    <label class="ext-inline">粗细 <input type="range" class="ext-width" min="1" max="24" value="3"></label>' +
      '    <span class="ext-widthval">3 px</span>' +
      '  </div>' +
      '  <div class="ext-toolrow">' +
      '    <button class="ext-btn ext-undo">撤销</button>' +
      '    <button class="ext-btn ext-clear">清空画布</button>' +
      '    <button class="ext-btn ext-save primary">保存为 PNG</button>' +
      '    <span class="ext-hint">按住鼠标拖动绘制；形状工具会随拖动实时预览。</span>' +
      '  </div>' +
      '  <div class="ext-drawbody"><canvas class="ext-canvas" width="1000" height="560"></canvas></div>' +
      '  <div class="ext-foot">绘图内容仅保存在本机，不上传任何服务器。</div>' +
      '</div>';
    root.appendChild(mask);

    const canvas = mask.querySelector('.ext-canvas');
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    ctx.lineCap = 'round';
    ctx.lineJoin = 'round';

    let tool = 'pencil';
    let color = '#1f2733';
    let width = 3;
    let drawing = false;
    let start = null;
    let snapshot = null;
    const history = [];

    function saveHistory() {
      history.push(ctx.getImageData(0, 0, canvas.width, canvas.height));
      if (history.length > 20) history.shift();
    }

    function position(e) {
      const rect = canvas.getBoundingClientRect();
      return {
        x: (e.clientX - rect.left) * canvas.width / rect.width,
        y: (e.clientY - rect.top) * canvas.height / rect.height
      };
    }

    function applyStyle() {
      ctx.strokeStyle = tool === 'eraser' ? '#ffffff' : color;
      ctx.fillStyle = '#ffffff';
      ctx.lineWidth = tool === 'eraser' ? width * 3 : width;
      ctx.globalCompositeOperation = 'source-over';
    }

    function drawShape(from, to) {
      ctx.clearRect(0, 0, canvas.width, canvas.height);
      if (snapshot) ctx.putImageData(snapshot, 0, 0);
      applyStyle();
      ctx.beginPath();
      if (tool === 'line') {
        ctx.moveTo(from.x, from.y); ctx.lineTo(to.x, to.y);
      } else if (tool === 'rect') {
        ctx.rect(from.x, from.y, to.x - from.x, to.y - from.y);
      } else if (tool === 'circle') {
        const cx = (from.x + to.x) / 2, cy = (from.y + to.y) / 2;
        const rx = Math.abs(to.x - from.x) / 2, ry = Math.abs(to.y - from.y) / 2;
        ctx.ellipse(cx, cy, rx, ry, 0, 0, Math.PI * 2);
      }
      ctx.stroke();
    }

    canvas.addEventListener('mousedown', e => {
      drawing = true;
      saveHistory();
      snapshot = ctx.getImageData(0, 0, canvas.width, canvas.height);
      start = position(e);
      applyStyle();
      if (tool === 'pencil' || tool === 'eraser') {
        ctx.beginPath();
        ctx.moveTo(start.x, start.y);
      }
    });

    canvas.addEventListener('mousemove', e => {
      if (!drawing) return;
      const p = position(e);
      if (tool === 'pencil' || tool === 'eraser') {
        applyStyle();
        ctx.lineTo(p.x, p.y);
        ctx.stroke();
      } else {
        drawShape(start, p);
      }
    });

    const finish = () => {
      if (!drawing) return;
      drawing = false;
      snapshot = null;
      start = null;
    };
    canvas.addEventListener('mouseup', finish);
    canvas.addEventListener('mouseleave', finish);

    mask.querySelectorAll('.ext-tool').forEach(btn => {
      btn.onclick = () => {
        tool = btn.dataset.tool;
        mask.querySelectorAll('.ext-tool').forEach(b => b.classList.toggle('active', b === btn));
      };
    });

    const colorInput = mask.querySelector('.ext-color');
    colorInput.oninput = e => { color = e.target.value; };
    COLORS.forEach(hex => {
      const swatch = document.createElement('span');
      swatch.className = 'ext-swatch';
      swatch.style.background = hex;
      swatch.title = hex;
      swatch.onclick = () => { color = hex; colorInput.value = hex; };
      mask.querySelector('.ext-toolrow').appendChild(swatch);
    });

    const widthInput = mask.querySelector('.ext-width');
    const widthLabel = mask.querySelector('.ext-widthval');
    widthInput.oninput = e => { width = Number(e.target.value); widthLabel.textContent = width + ' px'; };

    mask.querySelector('.ext-undo').onclick = () => {
      const image = history.pop();
      if (image) ctx.putImageData(image, 0, 0);
      else global.UI.setStatus('没有可撤销的绘图步骤');
    };

    mask.querySelector('.ext-clear').onclick = () => {
      saveHistory();
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, canvas.width, canvas.height);
    };

    mask.querySelector('.ext-save').onclick = async () => {
      if (!global.api) { global.UI.setStatus('保存图片请在桌面程序中使用'); return; }
      const result = await global.api.saveDialog({
        title: '保存绘图',
        defaultPath: '绘图-' + Date.now() + '.png',
        filters: [{ name: 'PNG 图片', extensions: ['png'] }]
      });
      if (!result || result.canceled) return;
      const base64 = canvas.toDataURL('image/png').split(',')[1];
      const res = await global.api.writeFile(result.filePath, base64);
      global.UI.setStatus(res && res.ok !== false ? ('已保存图片：' + result.filePath) : '保存失败');
    };

    const close = () => mask.remove();
    mask.querySelector('.ext-close').onclick = close;
    mask.onclick = e => { if (e.target === mask) close(); };
  }

  global.ExtDraw = { openDraw };

})(window);
