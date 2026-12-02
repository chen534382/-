/**
 * ext-office.js —— 幻灯片编辑 与 Word 文档处理
 * ------------------------------------------------------------
 * 两个轻量入口，均基于开源组件且完全离线：
 *   · 幻灯片：自研轻量模型（借鉴 reveal.js 的“逐页 + 键盘翻页”思路），
 *             工程文件为 JSON，放映在本窗口内完成。
 *   · Word：mammoth.js（Apache-2.0）读取 docx，
 *           html-docx-js（MIT）生成 docx，编辑区为原生 contenteditable。
 */

(function (global) {
  'use strict';

  function base64ToArrayBuffer(base64) {
    const binary = atob(base64);
    const bytes = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
    return bytes.buffer;
  }

  function escapeHtml(s) {
    return String(s === null || s === undefined ? '' : s)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  }

  /* ================================================================ */
  /* 幻灯片编辑                                                        */
  /* ================================================================ */

  function newSlide() {
    return { title: '新幻灯片', text: '点击此处输入内容', image: '' };
  }

  function openSlides() {
    const deck = { name: '演示文稿', slides: [newSlide()] };
    let current = 0;
    let presenting = false;

    const root = document.getElementById('extension-root') || document.body;
    const mask = document.createElement('div');
    mask.className = 'ext-mask';
    mask.innerHTML =
      '<div class="ext-panel ext-panel-full">' +
      '  <div class="ext-head"><h3>幻灯片编辑</h3>' +
      '    <div class="ext-head-actions">' +
      '      <button class="ext-btn ext-add">新增页</button>' +
      '      <button class="ext-btn ext-del">删除页</button>' +
      '      <button class="ext-btn ext-open">打开</button>' +
      '      <button class="ext-btn ext-save">保存</button>' +
      '      <button class="ext-btn primary ext-play">放映</button>' +
      '      <button class="ext-close">关闭</button>' +
      '    </div>' +
      '  </div>' +
      '  <div class="ext-slide-layout">' +
      '    <div class="ext-slide-thumbs"></div>' +
      '    <div class="ext-slide-main">' +
      '      <div class="ext-slide-canvas">' +
      '        <h1 class="ext-slide-title" contenteditable="true"></h1>' +
      '        <div class="ext-slide-text" contenteditable="true"></div>' +
      '        <div class="ext-slide-image"></div>' +
      '      </div>' +
      '      <div class="ext-slide-controls">' +
      '        <button class="ext-btn ext-prev">上一页</button>' +
      '        <span class="ext-slide-page"></span>' +
      '        <button class="ext-btn ext-next">下一页</button>' +
      '        <button class="ext-btn ext-pickimg">插入图片</button>' +
      '        <input type="file" accept="image/*" class="ext-imgfile hidden">' +
      '        <span class="ext-hint">标题和正文可直接点击编辑，内容自动保存在内存中。</span>' +
      '      </div>' +
      '    </div>' +
      '  </div>' +
      '  <div class="ext-foot">放映时按 ← → 翻页，按 Esc 退出。工程保存为 JSON，可再次打开继续编辑。</div>' +
      '</div>';
    root.appendChild(mask);

    const thumbs = mask.querySelector('.ext-slide-thumbs');
    const titleEl = mask.querySelector('.ext-slide-title');
    const textEl = mask.querySelector('.ext-slide-text');
    const imageEl = mask.querySelector('.ext-slide-image');
    const pageEl = mask.querySelector('.ext-slide-page');
    const canvas = mask.querySelector('.ext-slide-canvas');

    /** 把编辑区内容写回当前页（切换页面前调用） */
    function commitCurrent() {
      if (!deck.slides[current]) return;
      deck.slides[current].title = titleEl.innerText;
      deck.slides[current].text = textEl.innerText;
    }

    function renderThumbs() {
      thumbs.innerHTML = '';
      deck.slides.forEach((slide, i) => {
        const item = document.createElement('div');
        item.className = 'ext-thumb' + (i === current ? ' active' : '');
        item.innerHTML = '<b>' + (i + 1) + '</b><span>' + escapeHtml(slide.title || '未命名') + '</span>';
        item.onclick = () => { commitCurrent(); current = i; renderSlide(); };
        thumbs.appendChild(item);
      });
    }

    function renderSlide() {
      const slide = deck.slides[current];
      if (!slide) return;
      titleEl.textContent = slide.title || '';
      textEl.textContent = slide.text || '';
      imageEl.innerHTML = slide.image ? '<img src="' + slide.image + '" alt="幻灯片图片">' : '';
      pageEl.textContent = '第 ' + (current + 1) + ' / ' + deck.slides.length + ' 页';
      canvas.classList.toggle('presenting', presenting);
      renderThumbs();
    }

    function close() { commitCurrent(); mask.remove(); }
    mask.querySelector('.ext-close').onclick = close;
    mask.onclick = e => { if (e.target === mask) close(); };

    mask.querySelector('.ext-add').onclick = () => {
      commitCurrent();
      deck.slides.splice(current + 1, 0, newSlide());
      current++;
      renderSlide();
    };
    mask.querySelector('.ext-del').onclick = () => {
      if (deck.slides.length <= 1) { global.UI.setStatus('至少保留一页'); return; }
      deck.slides.splice(current, 1);
      current = Math.max(0, Math.min(current, deck.slides.length - 1));
      renderSlide();
    };
    mask.querySelector('.ext-prev').onclick = () => {
      if (current > 0) { commitCurrent(); current--; renderSlide(); }
    };
    mask.querySelector('.ext-next').onclick = () => {
      if (current < deck.slides.length - 1) { commitCurrent(); current++; renderSlide(); }
    };

    mask.querySelector('.ext-pickimg').onclick = () => {
      mask.querySelector('.ext-imgfile').click();
    };
    mask.querySelector('.ext-imgfile').onchange = e => {
      const file = e.target.files[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = () => {
        commitCurrent();
        deck.slides[current].image = String(reader.result);
        renderSlide();
        global.UI.setStatus('图片已插入当前页');
      };
      reader.readAsDataURL(file);
    };

    mask.querySelector('.ext-save').onclick = async () => {
      if (!global.api) { global.UI.setStatus('保存工程请在桌面程序中使用'); return; }
      commitCurrent();
      const target = await global.api.saveDialog({
        title: '保存幻灯片工程',
        defaultPath: '演示文稿.json',
        filters: [{ name: '幻灯片工程', extensions: ['json'] }]
      });
      if (!target || target.canceled) return;
      const res = await global.FileIO.saveText(target.filePath, JSON.stringify(deck, null, 2));
      global.UI.setStatus(res && res.ok !== false ? ('已保存幻灯片：' + target.filePath) : '保存失败');
    };

    mask.querySelector('.ext-open').onclick = async () => {
      if (!global.api) { global.UI.setStatus('打开工程请在桌面程序中使用'); return; }
      const r = await global.api.openDialog({
        title: '打开幻灯片工程',
        properties: ['openFile'],
        filters: [{ name: '幻灯片工程', extensions: ['json'] }]
      });
      if (!r || r.canceled) return;
      try {
        const file = await global.api.readFile(r.filePaths[0]);
        const data = JSON.parse(new TextDecoder('utf-8').decode(base64ToArrayBuffer(file.data)));
        if (!data || !Array.isArray(data.slides) || !data.slides.length) throw new Error('文件格式不正确');
        deck.slides = data.slides;
        deck.name = data.name || '演示文稿';
        current = 0;
        renderSlide();
        global.UI.setStatus('已打开幻灯片工程');
      } catch (err) {
        global.UI.setStatus('打开失败：' + err.message);
      }
    };

    function setPresenting(on) {
      presenting = on;
      document.body.classList.toggle('ext-presenting', on);
      renderSlide();
    }

    function onKey(e) {
      if (!presenting) return;
      if (e.key === 'ArrowRight' || e.key === 'PageDown') { e.preventDefault(); mask.querySelector('.ext-next').click(); }
      else if (e.key === 'ArrowLeft' || e.key === 'PageUp') { e.preventDefault(); mask.querySelector('.ext-prev').click(); }
      else if (e.key === 'Escape') { e.preventDefault(); setPresenting(false); }
    }
    document.addEventListener('keydown', onKey);

    mask.querySelector('.ext-play').onclick = () => {
      commitCurrent();
      setPresenting(!presenting);
      global.UI.setStatus(presenting ? '放映中：← → 翻页，Esc 退出' : '已退出放映');
    };

    // 退出面板时清理放映状态与键盘监听
    const observer = new MutationObserver(() => {
      if (!document.body.contains(mask)) {
        document.removeEventListener('keydown', onKey);
        document.body.classList.remove('ext-presenting');
        observer.disconnect();
      }
    });
    observer.observe(document.body, { childList: true, subtree: true });

    renderSlide();
  }

  /* ================================================================ */
  /* Word 文档处理                                                      */
  /* ================================================================ */

  function openWord() {
    const root = document.getElementById('extension-root') || document.body;
    const mask = document.createElement('div');
    mask.className = 'ext-mask';
    mask.innerHTML =
      '<div class="ext-panel ext-panel-full">' +
      '  <div class="ext-head"><h3>Word 文档处理</h3>' +
      '    <div class="ext-head-actions">' +
      '      <button class="ext-btn ext-open">打开 docx</button>' +
      '      <button class="ext-btn ext-save">保存为 docx</button>' +
      '      <button class="ext-btn ext-txt">导出 TXT</button>' +
      '      <button class="ext-close">关闭</button>' +
      '    </div>' +
      '  </div>' +
      '  <div class="ext-toolrow">' +
      '    <button class="ext-btn ext-cmd" data-cmd="bold"><b>B</b></button>' +
      '    <button class="ext-btn ext-cmd" data-cmd="italic"><i>I</i></button>' +
      '    <button class="ext-btn ext-cmd" data-cmd="underline"><u>U</u></button>' +
      '    <button class="ext-btn ext-cmd" data-cmd="insertUnorderedList">项目符号</button>' +
      '    <button class="ext-btn ext-cmd" data-cmd="insertOrderedList">编号列表</button>' +
      '    <button class="ext-btn ext-cmd" data-cmd="justifyLeft">左对齐</button>' +
      '    <button class="ext-btn ext-cmd" data-cmd="justifyCenter">居中</button>' +
      '    <label class="ext-inline">文字颜色 <input type="color" class="ext-wordcolor" value="#1f2733"></label>' +
      '  </div>' +
      '  <div class="ext-wordbody" contenteditable="true"><h2>新建文档</h2><p>在这里输入正文内容……</p></div>' +
      '  <div class="ext-foot">docx 读取使用 mammoth.js（Apache-2.0），生成使用 html-docx-js（MIT），全程离线。</div>' +
      '</div>';
    root.appendChild(mask);

    const editor = mask.querySelector('.ext-wordbody');
    const close = () => mask.remove();
    mask.querySelector('.ext-close').onclick = close;
    mask.onclick = e => { if (e.target === mask) close(); };

    mask.querySelectorAll('.ext-cmd').forEach(btn => {
      btn.onclick = () => {
        editor.focus();
        document.execCommand(btn.dataset.cmd, false, null);
      };
    });
    mask.querySelector('.ext-wordcolor').oninput = e => {
      editor.focus();
      document.execCommand('foreColor', false, e.target.value);
    };

    mask.querySelector('.ext-open').onclick = async () => {
      if (!global.api) { global.UI.setStatus('打开 docx 请在桌面程序中使用'); return; }
      if (!global.mammoth) { global.UI.setStatus('Word 组件未加载：vendor/mammoth.browser.min.js'); return; }
      const r = await global.api.openDialog({
        title: '打开 Word 文档',
        properties: ['openFile'],
        filters: [{ name: 'Word 文档', extensions: ['docx'] }]
      });
      if (!r || r.canceled) return;
      try {
        const file = await global.api.readFile(r.filePaths[0]);
        const result = await global.mammoth.convertToHtml({ arrayBuffer: base64ToArrayBuffer(file.data) });
        editor.innerHTML = result.value || '<p>（文档为空）</p>';
        if (result.messages && result.messages.length) {
          global.UI.setStatus('已打开文档（部分格式已简化）');
        } else {
          global.UI.setStatus('已打开 Word 文档');
        }
      } catch (err) {
        global.UI.setStatus('打开失败：' + err.message);
      }
    };

    mask.querySelector('.ext-save').onclick = async () => {
      if (!global.api) { global.UI.setStatus('保存 docx 请在桌面程序中使用'); return; }
      if (!global.htmlDocx) { global.UI.setStatus('Word 组件未加载：vendor/html-docx.js'); return; }
      const target = await global.api.saveDialog({
        title: '保存为 Word 文档',
        defaultPath: '文档.docx',
        filters: [{ name: 'Word 文档', extensions: ['docx'] }]
      });
      if (!target || target.canceled) return;
      try {
        const html = '<!DOCTYPE html><html><head><meta charset="utf-8"></head><body>' +
          editor.innerHTML + '</body></html>';
        const blob = global.htmlDocx.asBlob(html);
        const buffer = await blob.arrayBuffer();
        const res = await global.FileIO.saveBuffer(target.filePath, buffer);
        global.UI.setStatus(res && res.ok !== false ? ('已保存 Word 文档：' + target.filePath) : '保存失败');
      } catch (err) {
        global.UI.setStatus('保存失败：' + err.message);
      }
    };

    mask.querySelector('.ext-txt').onclick = async () => {
      if (!global.api) { global.UI.setStatus('导出 TXT 请在桌面程序中使用'); return; }
      const target = await global.api.saveDialog({
        title: '导出为文本',
        defaultPath: '文档.txt',
        filters: [{ name: '文本文件', extensions: ['txt'] }]
      });
      if (!target || target.canceled) return;
      const res = await global.FileIO.saveText(target.filePath, editor.innerText);
      global.UI.setStatus(res && res.ok !== false ? '已导出文本' : '导出失败');
    };
  }

  global.ExtOffice = { openSlides, openWord };

})(window);
