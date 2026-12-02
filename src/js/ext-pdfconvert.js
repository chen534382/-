/**
 * ext-pdfconvert.js —— PDF 与其他格式互转（纯本地）
 * ------------------------------------------------------------
 * 其他格式 → PDF：当前工作簿 / 本地 xlsx、csv、json、txt 经本地渲染后导出 PDF；
 * PDF → 其他格式：用 pdf.js 提取文本，转成 txt / csv / xlsx，或将每页渲染为 PNG。
 * 不上传文件、不调用任何在线转换服务。
 */

(function (global) {
  'use strict';

  let pdfState = null;

  function ensureLib() {
    if (!global.pdfjsLib) throw new Error('PDF 组件未加载：vendor/pdf.min.js');
    global.pdfjsLib.GlobalWorkerOptions.workerSrc = 'vendor/pdf.worker.min.js';
  }

  function extOf(name) {
    const m = /\.([^.]+)$/.exec(String(name || ''));
    return m ? m[1].toLowerCase() : '';
  }

  function base64Bytes(dataUrl) {
    const raw = String(dataUrl).split(',')[1] || '';
    const bin = atob(raw);
    const out = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  }

  /** 从 PDF 提取的纯文本生成工作表：按制表符 / 逗号 / 多空格分列 */
  function textToWorkbook(text, title) {
    const M = global.SheetModel;
    const wb = new M.Workbook();
    wb.name = title || 'PDF文本';
    const sheet = wb.sheets[0];
    sheet.name = 'PDF文本';
    const lines = String(text).split(/\r?\n/);
    lines.forEach((line, r) => {
      const trimmed = line.trim();
      if (!trimmed) return;
      let parts;
      if (trimmed.indexOf('\t') >= 0) parts = trimmed.split('\t');
      else if (trimmed.indexOf(',') >= 0) parts = trimmed.split(',');
      else parts = trimmed.split(/\s{2,}/);
      parts.forEach((part, c) => {
        const value = part.trim();
        if (value !== '') sheet.setValue(r, c, value);
      });
    });
    sheet.rowCount = Math.max(100, lines.length + 5);
    sheet.colCount = Math.max(26, 12);
    return wb;
  }

  async function loadPdfFromDisk() {
    if (!global.api) throw new Error('选择文件请在桌面程序中使用');
    const picked = await global.api.openDialog({
      title: '选择 PDF 文件',
      properties: ['openFile'],
      filters: [{ name: 'PDF 文件', extensions: ['pdf'] }]
    });
    if (!picked || picked.canceled || !picked.filePaths.length) return null;
    const filePath = picked.filePaths[0];
    const res = await global.api.readFile(filePath);
    if (!res || !res.ok) throw new Error((res && res.error) || '读取 PDF 失败');
    const bytes = Uint8Array.from(atob(res.data), ch => ch.charCodeAt(0));
    ensureLib();
    const doc = await global.pdfjsLib.getDocument({ data: bytes }).promise;
    pdfState = { doc, name: filePath.split(/[\\/]/).pop(), path: filePath };
    return pdfState;
  }

  async function allText(doc) {
    const parts = [];
    for (let n = 1; n <= doc.numPages; n++) {
      const page = await doc.getPage(n);
      const content = await page.getTextContent();
      parts.push('----- 第 ' + n + ' 页 -----\n' + content.items.map(x => x.str).join(' '));
    }
    return parts.join('\n\n');
  }

  function open() {
    document.querySelectorAll('.pdfconvert-mask').forEach(x => x.remove());
    ensureLibSafe();

    const root = document.getElementById('extension-root') || document.body;
    const mask = document.createElement('div');
    mask.className = 'ext-mask pdfconvert-mask';
    mask.innerHTML =
      '<div class="ext-panel ext-panel-wide">' +
      '  <div class="ext-head"><h3>PDF 格式互转</h3><button class="ext-close">关闭</button></div>' +
      '  <div class="ext-toolrow">' +
      '    <button class="ext-btn pc-tab active" data-tab="to">其他格式 → PDF</button>' +
      '    <button class="ext-btn pc-tab" data-tab="from">PDF → 其他格式</button>' +
      '  </div>' +
      '  <div class="pc-to">' +
      '    <label class="ext-field">来源</label>' +
      '    <select class="ext-select pc-source"><option value="current">当前工作簿</option>' +
      '      <option value="file">本地文件（xlsx / csv / json / txt）</option></select>' +
      '    <div class="ext-fileline hidden"><span class="ext-filename pc-filename">尚未选择文件</span>' +
      '      <button class="ext-btn pc-pick">选择文件</button></div>' +
      '    <div class="ext-note">导出使用本机 PDF 渲染，纸张与方向请在“打印设置”中预先选择；也可直接使用“导出 PDF”按钮。</div>' +
      '    <div class="ext-actions"><button class="ext-btn primary pc-to-run">导出为 PDF</button></div>' +
      '  </div>' +
      '  <div class="pc-from hidden">' +
      '    <div class="ext-toolrow"><button class="ext-btn pc-pickpdf">选择 PDF 文件</button>' +
      '      <span class="ext-hint pc-pdfname">未选择文件</span></div>' +
      '    <label class="ext-field">转换目标</label>' +
      '    <div class="ext-toolrow">' +
      '      <button class="ext-btn pc-target active" data-target="txt">TXT 文本</button>' +
      '      <button class="ext-btn pc-target" data-target="csv">CSV 表格</button>' +
      '      <button class="ext-btn pc-target" data-target="xlsx">XLSX 工作簿</button>' +
      '      <button class="ext-btn pc-target" data-target="png">PNG 图片（每页）</button>' +
      '    </div>' +
      '    <div class="ext-actions"><button class="ext-btn primary pc-from-run">开始转换</button></div>' +
      '  </div>' +
      '  <div class="ext-foot">所有转换均在本机完成，文件不会上传到任何服务器。</div>' +
      '</div>';
    root.appendChild(mask);

    const q = sel => mask.querySelector(sel);
    const qAll = sel => Array.from(mask.querySelectorAll(sel));
    q('.ext-close').onclick = () => mask.remove();
    mask.onclick = e => { if (e.target === mask) mask.remove(); };
    qAll('.pc-tab').forEach(btn => btn.onclick = () => {
      qAll('.pc-tab').forEach(b => b.classList.toggle('active', b === btn));
      q('.pc-to').classList.toggle('hidden', btn.dataset.tab !== 'to');
      q('.pc-from').classList.toggle('hidden', btn.dataset.tab !== 'from');
    });

    let sourceFile = null;
    let target = 'txt';
    q('.pc-source').onchange = e => q('.ext-fileline').classList.toggle('hidden', e.target.value !== 'file');
    q('.pc-pick').onclick = async () => {
      if (!global.api) { global.UI.setStatus('选择文件请在桌面程序中使用'); return; }
      const r = await global.api.openDialog({
        title: '选择要转成 PDF 的文件',
        properties: ['openFile'],
        filters: [{ name: '支持的文件', extensions: ['xlsx', 'xlsm', 'csv', 'json', 'txt'] }]
      });
      if (r && !r.canceled) {
        sourceFile = r.filePaths[0];
        q('.pc-filename').textContent = sourceFile;
      }
    };
    q('.pc-to-run').onclick = async () => {
      try {
        let wb;
        let name;
        if (q('.pc-source').value === 'file') {
          if (!sourceFile) { global.UI.setStatus('请先选择文件'); return; }
          wb = await global.FileIO.readPath(sourceFile);
          name = sourceFile.replace(/\.[^.]+$/, '');
        } else {
          wb = global.App.state.workbook;
          name = wb.name || '工作簿';
        }
        const evalMap = global.FormulaEngine.evaluateAll(wb);
        await global.ExtPrint.exportPdf(wb, evalMap, name);
        mask.remove();
      } catch (err) {
        global.UI.setStatus('转换失败：' + err.message);
      }
    };

    qAll('.pc-target').forEach(btn => btn.onclick = () => {
      target = btn.dataset.target;
      qAll('.pc-target').forEach(b => b.classList.toggle('active', b === btn));
    });
    q('.pc-pickpdf').onclick = async () => {
      try {
        const state = await loadPdfFromDisk();
        if (state) q('.pc-pdfname').textContent = state.name + '（' + state.doc.numPages + ' 页）';
      } catch (err) {
        global.UI.setStatus('打开 PDF 失败：' + err.message);
      }
    };
    q('.pc-from-run').onclick = async () => {
      try {
        let state = pdfState;
        if (!state) state = await loadPdfFromDisk();
        if (!state) { global.UI.setStatus('请先选择 PDF 文件'); return; }
        if (!global.api) { global.UI.setStatus('保存文件请在桌面程序中使用'); return; }
        global.UI.setStatus('正在转换 PDF…');

        if (target === 'png') {
          const picked = await global.api.openDialog({
            title: '选择保存图片的文件夹',
            properties: ['openDirectory']
          });
          if (!picked || picked.canceled) return;
          const dir = picked.filePaths[0];
          const base = state.name.replace(/\.pdf$/i, '');
          for (let n = 1; n <= state.doc.numPages; n++) {
            const page = await state.doc.getPage(n);
            const viewport = page.getViewport({ scale: 1.5 });
            const canvas = document.createElement('canvas');
            canvas.width = viewport.width;
            canvas.height = viewport.height;
            await page.render({ canvasContext: canvas.getContext('2d'), viewport }).promise;
            const out = dir + '/' + base + '_第' + n + '页.png';
            const res = await global.api.writeFile(out, base64Bytes(canvas.toDataURL('image/png')));
            if (res && res.ok === false) throw new Error(res.error || '图片写入失败');
          }
          global.UI.setStatus('已导出 ' + state.doc.numPages + ' 张 PNG 图片到：' + dir);
          mask.remove();
          return;
        }

        const text = await allText(state.doc);
        const baseName = state.name.replace(/\.pdf$/i, '');
        if (target === 'txt') {
          const out = await global.api.saveDialog({
            title: '保存 PDF 文本',
            defaultPath: baseName + '.txt',
            filters: [{ name: '文本文件', extensions: ['txt'] }]
          });
          if (!out || out.canceled) return;
          await global.FileIO.saveText(out.filePath, text);
          global.UI.setStatus('已保存：' + out.filePath);
        } else {
          const wb = textToWorkbook(text, baseName);
          const evalMap = global.FormulaEngine.evaluateAll(wb);
          const data = target === 'csv' ? global.FileIO.buildCSV(wb, evalMap, 0)
            : global.FileIO.buildXLSX(wb, evalMap);
          const out = await global.api.saveDialog({
            title: '保存转换结果',
            defaultPath: baseName + '.' + target,
            filters: [{ name: target === 'csv' ? 'CSV 表格' : 'Excel 工作簿', extensions: [target] }]
          });
          if (!out || out.canceled) return;
          const res = typeof data === 'string'
            ? await global.FileIO.saveText(out.filePath, data)
            : await global.FileIO.saveBuffer(out.filePath, data);
          if (res && res.ok === false) throw new Error(res.error || '写入失败');
          global.UI.setStatus('已保存：' + out.filePath);
        }
        mask.remove();
      } catch (err) {
        global.UI.setStatus('转换失败：' + err.message);
      }
    };
  }

  function ensureLibSafe() {
    try { ensureLib(); } catch (err) { global.UI.setStatus(err.message); }
  }

  global.ExtPDFConvert = { open, textToWorkbook };

})(window);
