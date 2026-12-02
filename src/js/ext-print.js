/**
 * ext-print.js —— 打印与 PDF 处理
 * ------------------------------------------------------------
 * 设计原则：
 *   1. 打印内容由当前工作簿生成“专用 HTML”，不包含工具栏与网格控件；
 *   2. PDF 由 Electron 原生 printToPDF 在本地生成，不上传任何数据；
 *   3. PDF 查看/文本提取使用 pdf.js（Apache-2.0），完全离线。
 */

(function (global) {
  'use strict';

  const M = global.SheetModel;

  /** 用户最近一次选择的打印设置（仅保存在内存中，不影响数据文件） */
  let printOptions = { pageSize: 'A4', landscape: false };
  function currentPrintOptions() { return Object.assign({}, printOptions); }

  /** HTML 转义，避免单元格文本破坏打印页面 */
  function escapeHtml(value) {
    return String(value === null || value === undefined ? '' : value)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

  /** 数字格式：与网格显示保持一致（含自定义小数位） */
  function formatByStyle(value, style) {
    return M.formatDisplay(value, typeof style === 'string' ? { fmt: style } : style);
  }

  /** 单元格 -> 显示文本（公式取计算结果） */
  function cellText(sheet, row, col, evalMap) {
    const cell = sheet.cell(row, col, false);
    if (!cell) return '';
    const raw = cell.v;
    let value = raw;
    if (typeof raw === 'string' && raw.charAt(0) === '=') {
      const key = sheet.name + '!' + M.addr(row, col);
      value = evalMap[key] !== undefined ? evalMap[key] : '';
    }
    return formatByStyle(value, cell.s);
  }

  /** 单元格样式 -> 内联 CSS（打印窗口无需外部样式表） */
  function cellCss(cell) {
    const s = (cell && cell.s) || M.defaultStyle();
    const align = s.align === 'center' ? 'center' : (s.align === 'right' ? 'right' : 'left');
    const valign = s.valign === 'top' ? 'top' : (s.valign === 'bottom' ? 'bottom' : 'middle');
    return [
      'font-family:' + escapeHtml(s.font || 'Microsoft YaHei') + ',sans-serif',
      'font-size:' + (Number(s.size) || 11) + 'pt',
      'color:' + escapeHtml(s.color || '#1f2733'),
      'background:' + escapeHtml(s.bg || '#ffffff'),
      'text-align:' + align,
      'vertical-align:' + valign,
      s.bold ? 'font-weight:700' : '',
      s.italic ? 'font-style:italic' : '',
      s.underline ? 'text-decoration:underline' : '',
      s.border
        ? 'border:' + ({ thin: 1, medium: 2, thick: 3 }[s.borderWidth] || 1) + 'px solid #9aa5b1'
        : 'border:1px solid #e3e6ec'
    ].filter(Boolean).join(';');
  }

  const PAGE_SIZES = [
    { value: 'A4', label: 'A4（210 × 297 毫米）' },
    { value: 'A5', label: 'A5（148 × 210 毫米）' },
    { value: 'B5', label: 'B5（176 × 250 毫米）' },
    { value: 'Letter', label: 'Letter（信纸）' },
    { value: 'Legal', label: 'Legal（法律用纸）' }
  ];

  /** 生成 printable HTML：每个工作表独立分页，纸张与方向由 options 指定 */
  function buildPrintHTML(wb, evalMap, options) {
    const opts = options || {};
    const size = PAGE_SIZES.some(p => p.value === opts.pageSize) ? opts.pageSize : 'A4';
    const orientation = opts.landscape ? 'landscape ' : '';
    const sections = wb.sheets.map(sheet => {
      const range = sheet.dataRange();
      const rows = [];
      // 至少输出表头 A 行，保证空表也能打印出页面
      let maxR = Math.max(range.r2, 0);
      let maxC = Math.max(range.c2, 0);
      (sheet.merges || []).forEach(m => {
        if (m.r2 > maxR) maxR = m.r2;
        if (m.c2 > maxC) maxC = m.c2;
      });
      for (let r = 0; r <= maxR; r++) {
        const cells = [];
        for (let c = 0; c <= maxC; c++) {
          if (sheet.hiddenRows.indexOf(r) >= 0) continue;
          if (sheet.isMergeCovered && sheet.isMergeCovered(r, c)) continue;
          const merge = (sheet.merges || []).find(m => m.r1 === r && m.c1 === c);
          const span = merge
            ? ' colspan="' + (merge.c2 - merge.c1 + 1) + '" rowspan="' + (merge.r2 - merge.r1 + 1) + '"'
            : '';
          const cell = sheet.cell(r, c, false);
          cells.push('<td' + span + ' style="' + cellCss(cell) + '">' +
            escapeHtml(cellText(sheet, r, c, evalMap)) + '</td>');
        }
        if (!cells.length) continue;
        const isHeader = r === range.r1 && range.r2 > range.r1;
        rows.push('<tr>' + (isHeader ? cells.map(td => td.replace('<td', '<th')).join('') : cells.join('')) + '</tr>');
      }
      return '<section class="sheet-page">' +
        '<h2>' + escapeHtml(sheet.name) + '</h2>' +
        '<table>' + rows.join('') + '</table>' +
        '</section>';
    }).join('');

    return '<!DOCTYPE html><html lang="zh-CN"><head><meta charset="UTF-8">' +
      '<title>' + escapeHtml(wb.name || '工作簿') + '</title>' +
      '<style>' +
      '@page { size: ' + orientation + size + '; margin: 14mm; }' +
      'body { margin:0; font-family:"Microsoft YaHei",sans-serif; color:#1f2733; }' +
      '.sheet-page { page-break-after: always; margin-bottom: 20px; }' +
      '.sheet-page:last-child { page-break-after: auto; }' +
      'h2 { font-size:16px; margin:0 0 10px; color:#217346; }' +
      'table { border-collapse:collapse; width:100%; table-layout:fixed; word-break:break-all; }' +
      'th,td { padding:4px 6px; min-width:56px; overflow:hidden; }' +
      'th { font-weight:700; }' +
      '</style></head><body>' + sections + '</body></html>';
  }

  /** 打印当前工作簿 */
  async function printWorkbook(wb, evalMap, options) {
    const settings = Object.assign({}, printOptions, options || {});
    printOptions = settings;
    const html = buildPrintHTML(wb, evalMap, settings);
    if (!global.api || typeof global.api.printDocument !== 'function') {
      // 浏览器预览模式降级：打开新窗口后由用户自行 Ctrl+P
      const win = window.open('', '_blank');
      if (win) { win.document.write(html); win.document.close(); }
      global.UI.setStatus('已生成打印页面，请在浏览器中打印');
      return;
    }
    const result = await global.api.printDocument(html, settings);
    global.UI.setStatus(result.ok ? '已发送到打印机' : ('打印取消或失败：' + (result.error || '未知原因')));
  }

  /** 导出当前工作簿为 PDF */
  async function exportPdf(wb, evalMap, defaultName, options) {
    const settings = Object.assign({}, printOptions, options || {});
    printOptions = settings;
    if (!global.api || typeof global.api.exportPdf !== 'function') {
      global.UI.setStatus('导出 PDF 请在桌面程序中使用');
      return;
    }
    let filePath = null;
    const result = await global.api.saveDialog({
      title: '导出为 PDF',
      defaultPath: (defaultName || '工作簿') + '.pdf',
      filters: [{ name: 'PDF 文件', extensions: ['pdf'] }]
    });
    if (!result || result.canceled) return;
    filePath = result.filePath;

    global.UI.setStatus('正在生成 PDF…');
    const res = await global.api.exportPdf(buildPrintHTML(wb, evalMap, settings), filePath, settings);
    global.UI.setStatus(res.ok ? ('已导出 PDF：' + filePath) : ('导出失败：' + (res.error || '未知原因')));
  }

  /** 打印设置面板：纸张尺寸与打印方向 */
  function openPrintSettings(wb, evalMap, defaultName) {
    document.querySelectorAll('.print-settings-mask').forEach(x => x.remove());
    const root = document.getElementById('extension-root') || document.body;
    const mask = document.createElement('div');
    mask.className = 'ext-mask print-settings-mask';
    mask.innerHTML =
      '<div class="ext-panel">' +
      '  <div class="ext-head"><h3>打印设置</h3><button class="ext-close">关闭</button></div>' +
      '  <label class="ext-field">纸张尺寸</label>' +
      '  <select class="ext-select ps-size">' + PAGE_SIZES.map(p =>
        '<option value="' + p.value + '">' + p.label + '</option>').join('') + '</select>' +
      '  <label class="ext-field">打印方向</label>' +
      '  <div class="cs-checks ps-orient">' +
      '    <label><input type="radio" name="ps-orient" value="portrait" checked> 纵向</label>' +
      '    <label><input type="radio" name="ps-orient" value="landscape"> 横向</label>' +
      '  </div>' +
      '  <div class="ext-note">每个工作表单独分页。设置对“打印”和“导出 PDF”同时生效，并在本次会话中保持。</div>' +
      '  <div class="ext-actions">' +
      '    <button class="ext-btn ps-pdf">导出 PDF</button>' +
      '    <button class="ext-btn primary ps-print">开始打印</button>' +
      '  </div>' +
      '</div>';
    root.appendChild(mask);
    const q = s => mask.querySelector(s);
    q('.ps-size').value = printOptions.pageSize;
    q('input[name="ps-orient"][value="' + (printOptions.landscape ? 'landscape' : 'portrait') + '"]').checked = true;
    q('.ext-close').onclick = () => mask.remove();
    mask.onclick = e => { if (e.target === mask) mask.remove(); };

    const settings = () => ({
      pageSize: q('.ps-size').value,
      landscape: q('input[name="ps-orient"]:checked').value === 'landscape'
    });
    q('.ps-print').onclick = async () => {
      printOptions = settings();
      mask.remove();
      await printWorkbook(wb, evalMap, printOptions);
    };
    q('.ps-pdf').onclick = async () => {
      printOptions = settings();
      mask.remove();
      await exportPdf(wb, evalMap, defaultName, printOptions);
    };
  }

  /* ---------------------------------------------------------------- */
  /* PDF 查看器（pdf.js）                                              */
  /* ---------------------------------------------------------------- */

  let pdfState = null;

  function ensurePdfLib() {
    if (!global.pdfjsLib) return false;
    global.pdfjsLib.GlobalWorkerOptions.workerSrc = 'vendor/pdf.worker.min.js';
    return true;
  }

  /** 创建 PDF 查看面板（复用统一的弹窗样式） */
  function openViewer() {
    if (!ensurePdfLib()) {
      global.UI.setStatus('PDF 组件未加载：vendor/pdf.min.js');
      return;
    }

    const root = document.getElementById('extension-root') || document.body;
    const mask = document.createElement('div');
    mask.className = 'ext-mask';
    mask.innerHTML =
      '<div class="ext-panel ext-panel-wide">' +
      '  <div class="ext-head"><h3>PDF 文件查看与文本提取</h3><button class="ext-close">关闭</button></div>' +
      '  <div class="ext-toolrow">' +
      '    <button class="ext-btn ext-pick">选择 PDF 文件</button>' +
      '    <button class="ext-btn ext-prev">上一页</button>' +
      '    <span class="ext-pageinfo">未打开文件</span>' +
      '    <button class="ext-btn ext-next">下一页</button>' +
      '    <button class="ext-btn ext-copy">复制本页文本</button>' +
      '    <button class="ext-btn ext-save">保存全部文本</button>' +
      '  </div>' +
      '  <div class="ext-pdfbody"><canvas class="ext-pdfcanvas"></canvas></div>' +
      '  <div class="ext-foot">本功能完全离线运行，PDF 文件不会上传到任何服务器。</div>' +
      '</div>';
    root.appendChild(mask);

    const close = () => { mask.remove(); pdfState = null; };
    mask.querySelector('.ext-close').onclick = close;
    mask.onclick = e => { if (e.target === mask) close(); };

    const canvas = mask.querySelector('.ext-pdfcanvas');
    const pageInfo = mask.querySelector('.ext-pageinfo');

    async function renderPage() {
      if (!pdfState || !pdfState.doc) return;
      const page = await pdfState.doc.getPage(pdfState.page);
      const viewport = page.getViewport({ scale: 1.35 });
      canvas.width = viewport.width;
      canvas.height = viewport.height;
      await page.render({ canvasContext: canvas.getContext('2d'), viewport }).promise;
      pageInfo.textContent = '第 ' + (pdfState.page + 1) + ' / ' + pdfState.doc.numPages + ' 页';
    }

    async function loadBytes(bytes, name) {
      const task = global.pdfjsLib.getDocument({ data: new Uint8Array(bytes) });
      const doc = await task.promise;
      pdfState = { doc, page: 1, name: name || 'document.pdf' };
      await renderPage();
      global.UI.setStatus('已打开 PDF：' + pdfState.name);
    }

    mask.querySelector('.ext-pick').onclick = async () => {
      try {
        let bytes = null, name = '';
        if (global.api) {
          const r = await global.api.openDialog({
            title: '选择 PDF 文件',
            properties: ['openFile'],
            filters: [{ name: 'PDF 文件', extensions: ['pdf'] }]
          });
          if (!r || r.canceled) return;
          const file = await global.api.readFile(r.filePaths[0]);
          if (!file.ok) throw new Error(file.error);
          bytes = Uint8Array.from(atob(file.data), ch => ch.charCodeAt(0));
          name = r.filePaths[0].split(/[\\/]/).pop();
        } else {
          const input = document.createElement('input');
          input.type = 'file'; input.accept = '.pdf';
          input.onchange = async () => {
            const f = input.files[0];
            if (f) await loadBytes(await f.arrayBuffer(), f.name);
          };
          input.click();
          return;
        }
        await loadBytes(bytes, name);
      } catch (err) {
        global.UI.setStatus('PDF 打开失败：' + err.message);
      }
    };

    mask.querySelector('.ext-prev').onclick = () => {
      if (pdfState && pdfState.page > 1) { pdfState.page--; renderPage(); }
    };
    mask.querySelector('.ext-next').onclick = () => {
      if (pdfState && pdfState.page < pdfState.doc.numPages) { pdfState.page++; renderPage(); }
    };

    async function pageText(pageNo) {
      if (!pdfState) return '';
      const page = await pdfState.doc.getPage(pageNo);
      const content = await page.getTextContent();
      return content.items.map(item => item.str).join(' ');
    }

    mask.querySelector('.ext-copy').onclick = async () => {
      if (!pdfState) return;
      const text = await pageText(pdfState.page);
      const ta = document.createElement('textarea');
      ta.value = text;
      ta.style.position = 'fixed'; ta.style.left = '-9999px';
      document.body.appendChild(ta); ta.select();
      try { document.execCommand('copy'); } catch (err) { /* 忽略 */ }
      ta.remove();
      global.UI.setStatus('已复制本页文本');
    };

    mask.querySelector('.ext-save').onclick = async () => {
      if (!pdfState) { global.UI.setStatus('请先打开 PDF 文件'); return; }
      if (!global.api) { global.UI.setStatus('保存文本请在桌面程序中使用'); return; }
      const total = pdfState.doc.numPages;
      const parts = [];
      for (let i = 1; i <= total; i++) {
        parts.push('----- 第 ' + i + ' 页 -----\n' + await pageText(i));
      }
      const target = await global.api.saveDialog({
        title: '保存 PDF 文本',
        defaultPath: pdfState.name.replace(/\.pdf$/i, '') + '.txt',
        filters: [{ name: '文本文件', extensions: ['txt'] }]
      });
      if (!target || target.canceled) return;
      const res = await global.FileIO.saveText(target.filePath, parts.join('\n\n'));
      global.UI.setStatus(res && res.ok !== false ? '已保存 PDF 文本' : '保存失败');
    };
  }

  global.ExtPrint = {
    buildPrintHTML,
    printWorkbook,
    exportPdf,
    openPrintSettings,
    currentPrintOptions,
    openViewer
  };

})(window);
