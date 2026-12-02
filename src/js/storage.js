/**
 * storage.js —— 本地存储封装
 * ------------------------------------------------------------
 * 所有数据都写入本机用户目录（app.getPath('userData')），
 * 不涉及任何云端上传。若主进程桥接不可用（例如在浏览器中预览），
 * 自动降级为 localStorage，方便开发调试。
 */

(function (global) {
  'use strict';

  function hasNativeApi() {
    return !!(global.api && typeof global.api.autosaveSave === 'function');
  }

  const Storage = {
    /** 读取自动保存的工作簿 JSON */
    async loadAutosave() {
      if (hasNativeApi()) {
        const data = await global.api.autosaveLoad();
        return data || null;
      }
      try {
        const raw = global.localStorage.getItem('localsheet.autosave');
        return raw ? JSON.parse(raw) : null;
      } catch (err) {
        return null;
      }
    },

    /** 写入自动保存的工作簿 JSON */
    async saveAutosave(json) {
      if (hasNativeApi()) return global.api.autosaveSave(json);
      try {
        global.localStorage.setItem('localsheet.autosave', JSON.stringify(json));
        return true;
      } catch (err) {
        return false;
      }
    },

    /** 读取配置项 */
    async get(key, fallback) {
      if (hasNativeApi()) {
        const value = await global.api.configGet(key);
        return value === undefined || value === null ? fallback : value;
      }
      try {
        const raw = global.localStorage.getItem('localsheet.' + key);
        return raw === null ? fallback : JSON.parse(raw);
      } catch (err) {
        return fallback;
      }
    },

    /** 写入配置项 */
    async set(key, value) {
      if (hasNativeApi()) return global.api.configSet(key, value);
      try {
        global.localStorage.setItem('localsheet.' + key, JSON.stringify(value));
        return true;
      } catch (err) {
        return false;
      }
    },

    /** 简易节流器：频繁编辑时避免每次都写磁盘 */
    debounce(fn, delay) {
      let timer = null;
      return function () {
        const args = arguments;
        clearTimeout(timer);
        timer = setTimeout(() => fn.apply(null, args), delay);
      };
    }
  };

  global.Storage = Storage;

})(window);
