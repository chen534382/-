/**
 * ai-bridge.js —— AI 能力预留接口（占位实现）
 * ------------------------------------------------------------
 * 【重要说明】
 * 1. 本文件不包含任何大模型 SDK、不内置任何付费 AI 能力；
 * 2. 默认实现不会发起任何网络请求，程序完全离线可用；
 * 3. 后续如需接入大模型，只需实现下面 callAI() 中的 TODO 部分，
 *    并在你自己的环境中配置 API 地址与密钥，其余代码无需改动。
 *
 * 【建议的扩展方式】
 *   AIBridge.configure({
 *     endpoint: 'https://你的服务地址/v1/chat/completions',
 *     apiKey: '你的密钥',
 *     model: '模型名称'
 *   });
 *   const result = await AIBridge.callAI('帮我求和 A1:A10', {
 *     sheetName: 'Sheet1',
 *     selection: 'A1:A10',
 *     values: [1, 2, 3]
 *   });
 *
 * 注意：接入 AI 属于用户自行配置的可选功能，请自行确认合规性与费用。
 */

(function (global) {
  'use strict';

  let settings = {
    endpoint: '',
    apiKey: '',
    model: ''
  };

  const AIBridge = {
    /** 当前是否已经由用户配置完成 */
    isConfigured() {
      return !!(settings.endpoint && settings.model);
    },

    /** 获取配置副本（不会暴露密钥给界面） */
    getSettings() {
      return {
        endpoint: settings.endpoint,
        model: settings.model,
        configured: this.isConfigured()
      };
    },

    /** 由用户自行填入配置；仅保存在内存中，不写入磁盘 */
    configure(config) {
      settings = Object.assign({}, settings, config || {});
      return this.isConfigured();
    },

    /**
     * 【预留接口】调用大模型。
     *
     * @param {string} prompt 用户输入的自然语言指令
     * @param {Object} context 当前表格上下文
     *        - sheetName {string}  当前工作表名
     *        - selection {string}  当前选区地址，例如 "A1:C5"
     *        - values {Array}      选区内的值（二维数组）
     * @returns {Promise<Object>} 统一返回 { ok, text, error }
     *
     * 默认直接返回“未接入”，不会联网。
     * 接入示例（由用户自行实现）：
     *
     *   const resp = await fetch(settings.endpoint, {
     *     method: 'POST',
     *     headers: {
     *       'Content-Type': 'application/json',
     *       'Authorization': 'Bearer ' + settings.apiKey
     *     },
     *     body: JSON.stringify({
     *       model: settings.model,
     *       messages: [
     *         { role: 'system', content: '你是表格助手，只输出可执行的公式或简短说明。' },
     *         { role: 'user', content: prompt + '\n表格上下文：' + JSON.stringify(context) }
     *       ]
     *     })
     *   });
     *   const data = await resp.json();
     *   return { ok: true, text: data.choices[0].message.content };
     */
    async callAI(prompt, context) {
      // ------------------------------------------------------------
      // TODO: 在这里接入你自己的模型服务。
      // 在用户显式配置之前，始终走下面的占位分支，保持完全离线。
      // ------------------------------------------------------------
      if (!this.isConfigured()) {
        return {
          ok: false,
          text: '',
          error: 'AI 接口尚未接入。本版本不包含任何内置 AI 或付费能力，请在 ai-bridge.js 中配置你自己的服务。'
        };
      }

      // 占位：即使配置了也不自动联网，需用户手动取消下面的注释。
      // return { ok: false, text: '', error: '请取消 ai-bridge.js 中 fetch 代码的注释以启用。' };

      return {
        ok: false,
        text: '',
        error: 'AI 接口为预留占位，默认不联网。请在 src/js/ai-bridge.js 中实现 callAI()。'
      };
    }
  };

  global.AIBridge = AIBridge;

})(window);
