/**
 * ext-protect.js —— 工作表保护
 * ------------------------------------------------------------
 * 保护当前工作表，防止误改；可预先把指定单元格标记为“始终可编辑”。
 * 口令采用简易摘要校验，定位是内部协作防误操作，不是高强度加密。
 */

(function (global) {
  'use strict';

  const M = global.SheetModel;

  function openProtection() {
    const sheet = global.App.state.workbook.activeSheet;
    const sel = global.App.state.selection;

    const root = document.getElementById('extension-root') || document.body;
    const mask = document.createElement('div');
    mask.className = 'ext-mask';
    const status = sheet.protected ? '已启用保护' : '未启用保护';
    mask.innerHTML =
      '<div class="ext-panel">' +
      '  <div class="ext-head"><h3>工作表保护</h3><button class="ext-close">关闭</button></div>' +
      '  <div class="ext-protect-status ' + (sheet.protected ? 'on' : '') + '">当前工作表「' + sheet.name + '」：' + status + '</div>' +
      (sheet.protected
        ? '<label class="ext-field">解除保护密码</label>' +
          '<input class="ext-input ext-password" type="password" placeholder="输入保护密码">' +
          '<div class="ext-actions"><button class="ext-btn primary ext-unprotect">解除保护</button></div>'
        : '<label class="ext-field">设置保护密码</label>' +
          '<input class="ext-input ext-password" type="password" placeholder="输入保护密码">' +
          '<input class="ext-input ext-confirm" type="password" placeholder="再次输入密码">' +
          '<div class="ext-actions"><button class="ext-btn primary ext-protect">启用保护</button></div>') +
      '  <div class="ext-note">保护后，未标记为“可编辑”的单元格无法修改、删除或粘贴。可编辑单元格用浅绿色底色提示。</div>' +
      '  <div class="ext-toolrow">' +
      '    <button class="ext-btn ext-unlock">将当前选区设为可编辑</button>' +
      '    <button class="ext-btn ext-lock">将当前选区设回锁定</button>' +
      '  </div>' +
      '  <div class="ext-foot">这是防误改的简易保护，不是文件加密。忘记密码可重新从自动保存的 JSON 中清除保护字段。</div>' +
      '</div>';
    root.appendChild(mask);

    function close() { mask.remove(); }
    mask.querySelector('.ext-close').onclick = close;
    mask.onclick = e => { if (e.target === mask) close(); };

    function changed(message) {
      global.App.recompute();
      global.App.render();
      global.UI.setStatus(message);
    }

    const protectBtn = mask.querySelector('.ext-protect');
    if (protectBtn) {
      protectBtn.onclick = () => {
        const pwd = mask.querySelector('.ext-password').value;
        const confirm = mask.querySelector('.ext-confirm').value;
        if (!pwd) { global.UI.setStatus('保护密码不能为空'); return; }
        if (pwd !== confirm) { global.UI.setStatus('两次输入的密码不一致'); return; }
        sheet.setProtection(pwd);
        close();
        changed('工作表保护已启用');
      };
    }

    const unprotectBtn = mask.querySelector('.ext-unprotect');
    if (unprotectBtn) {
      unprotectBtn.onclick = () => {
        const pwd = mask.querySelector('.ext-password').value;
        if (!sheet.checkProtection(pwd)) { global.UI.setStatus('密码不正确'); return; }
        sheet.clearProtection(pwd);
        close();
        changed('工作表保护已解除');
      };
    }

    mask.querySelector('.ext-unlock').onclick = () => {
      for (let r = sel.r1; r <= sel.r2; r++) {
        for (let c = sel.c1; c <= sel.c2; c++) sheet.setCellUnlocked(r, c, true);
      }
      close();
      changed('当前选区已标记为可编辑');
    };

    mask.querySelector('.ext-lock').onclick = () => {
      for (let r = sel.r1; r <= sel.r2; r++) {
        for (let c = sel.c1; c <= sel.c2; c++) sheet.setCellUnlocked(r, c, false);
      }
      close();
      changed('当前选区已恢复为锁定');
    };
  }

  /** 供 app.js 调用：受保护且未解锁时给出提示 */
  function guard(message) {
    const sheet = global.App.state.workbook.activeSheet;
    if (sheet.protected) {
      const cell = global.App.state.activeCell;
      if (sheet.isLocked(cell.r, cell.c)) {
        global.UI.setStatus('工作表已保护，当前单元格不可编辑');
        return false;
      }
    }
    return true;
  }

  global.ExtProtect = { openProtection, guard };

})(window);
