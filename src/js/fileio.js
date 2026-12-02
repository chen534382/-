/**
 * fileio.js —— xlsx / csv 导入导出
 * ------------------------------------------------------------
 * 基于 vendor/xlsx.min.js（xlsx-js-style 1.2.0，Apache-2.0）。
 * 该库是 SheetJS 社区的开源分支，支持读写单元格样式，
 * 因此字体/颜色/对齐/边框可以随 xlsx 文件一起保存。
 *
 * 所有读写都发生在本地，不上传任何数据。
 */

(function (global) {
  'use strict';

  const M = global.SheetModel;
  const XLSX = global.XLSX;

  /* ---------------------------------------------------------------- */
  /* 基础工具                                                          */
  /* ---------------------------------------------------------------- */

  function arrayBufferToBase64(buffer) {
    const bytes = new Uint8Array(buffer);
    let binary = '';
    const chunk = 0x8000; // 分块避免栈溢出
    for (let i = 0; i < bytes.length; i += chunk) {
      binary += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
    }
    return btoa(binary);
  }

  function base64ToArrayBuffer(base64) {
    const binary = atob(base64);
    const bytes = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
    return bytes.buffer;
  }

  /** #rrggbb -> FFrrggbb（xlsx 使用 ARGB） */
  function hexToArgb(hex) {
    if (!hex) return 'FF000000';
    let h = String(hex).replace('#', '').toUpperCase();
    if (h.length === 3) h = h.split('').map(x => x + x).join('');
    if (h.length === 6) h = 'FF' + h;
    if (h.length !== 8 || !/^[0-9A-F]+$/.test(h)) return 'FF000000';
    return h;
  }

  /** FFrrggbb -> #rrggbb */
  function argbToHex(argb) {
    if (!argb) return '#1f2733';
    let h = String(argb).toUpperCase();
    if (h.length === 8) h = h.slice(2);
    if (h.length === 6 && /^[0-9A-F]+$/.test(h)) return '#' + h.toLowerCase();
    return '#1f2733';
  }

  /** 垂直对齐映射 */
  function toXlsxVertical(v) {
    return v === 'top' ? 'top' : (v === 'bottom' ? 'bottom' : 'center');
  }
  function fromXlsxVertical(v) {
    return v === 'top' ? 'top' : (v === 'bottom' ? 'bottom' : 'middle');
  }

  const FMT_TO_XLSX = {
    general: 'General',
    number: '0.00',
    percent: '0.00%',
    currency: '"¥"#,##0.00'
  };
  const XLSX_TO_FMT = {
    'General': 'general',
    '0.00': 'number',
    '0.00%': 'percent',
    '"¥"#,##0.00': 'currency'
  };

  /** 按小数位数生成 xlsx 数字格式；decimals 为 null 时用各格式的默认两位 */
  function numFmtFor(st) {
    const dec = M.normalizeDecimals(st.decimals);
    if (dec === null) return FMT_TO_XLSX[st.fmt] || 'General';
    const zeros = dec > 0 ? '.' + '0'.repeat(dec) : '';
    if (st.fmt === 'percent') return '0' + zeros + '%';
    if (st.fmt === 'currency') return '"¥"#,##0' + zeros;
    return '0' + zeros;
  }

  /** 解析 xlsx 数字格式 -> { fmt, decimals } */
  function parseNumFmt(code) {
    const s = String(code || '');
    if (!s) return null;
    if (XLSX_TO_FMT[s]) return { fmt: XLSX_TO_FMT[s], decimals: null };
    if (s === 'General' || s === '@') return { fmt: 'general', decimals: null };
    const dot = /\.([0#]+)/.exec(s);
    const decimals = dot ? (dot[1].match(/0/g) || []).length : 0;
    if (s.indexOf('%') >= 0) return { fmt: 'percent', decimals };
    if (s.indexOf('¥') >= 0 || s.indexOf('$') >= 0) return { fmt: 'currency', decimals };
    if (/^[#,0.]+$/.test(s)) return { fmt: 'number', decimals };
    return null;
  }

  /** xlsx 边框线型 -> 本程序线型 */
  function borderWidthFrom(xlsxBorder) {
    const sides = ['top', 'bottom', 'left', 'right'];
    for (let i = 0; i < sides.length; i++) {
      const b = xlsxBorder && xlsxBorder[sides[i]];
      if (b && b.style && b.style !== 'none') {
        const w = String(b.style).toLowerCase();
        if (w === 'thick') return 'thick';
        if (w === 'medium' || w === 'double') return 'medium';
        return 'thin';
      }
    }
    return 'thin';
  }

  /* ---------------------------------------------------------------- */
  /* 导入：XLSX 工作簿 -> 本程序工作簿                                  */
  /* ---------------------------------------------------------------- */

  function fromXLSX(xbook, styleMap) {
    const wb = new M.Workbook();
    const extraStyles = styleMap || {};
    wb.sheets = xbook.SheetNames.map(name => {
      const xws = xbook.Sheets[name];
      const sheet = new M.Sheet(name);
      const ref = xws['!ref'] || 'A1';
      const range = XLSX.utils.decode_range(ref);

      for (let r = range.s.r; r <= range.e.r; r++) {
        for (let c = range.s.c; c <= range.e.c; c++) {
          const address = XLSX.utils.encode_cell({ r, c });
          const xc = xws[address];
          if (!xc) continue;

          let value = xc.v;
          if (xc.t === 'e') value = String(xc.v || '#ERROR!');
          if (xc.t === 'd' && xc.v instanceof Date) value = xc.v.toLocaleString('zh-CN');
          if (value === null || value === undefined) value = '';

          const cell = M.createCell(value);

          // 公式：保留原始公式文本
          if (xc.f) {
            cell.v = '=' + xc.f;
          }

          // 样式映射（xlsx-js-style 支持）
          if (xc.s && typeof xc.s === 'object') {
            const s = xc.s;
            if (s.font) {
              if (s.font.name) cell.s.font = s.font.name;
              if (s.font.sz) cell.s.size = Number(s.font.sz);
              cell.s.bold = !!s.font.b;
              cell.s.italic = !!s.font.i;
              cell.s.underline = !!s.font.u;
              if (s.font.color && s.font.color.rgb) cell.s.color = argbToHex(s.font.color.rgb);
            }
            if (s.fill && s.fill.fgColor && s.fill.fgColor.rgb) {
              cell.s.bg = argbToHex(s.fill.fgColor.rgb);
            }
            if (s.alignment) {
              if (s.alignment.horizontal) cell.s.align = s.alignment.horizontal === 'right' ? 'right'
                : (s.alignment.horizontal === 'center' ? 'center' : 'left');
              if (s.alignment.vertical) cell.s.valign = fromXlsxVertical(s.alignment.vertical);
            }
            if (s.border) {
              const sides = ['top', 'bottom', 'left', 'right'];
              cell.s.border = sides.some(k => s.border[k] && s.border[k].style);
              cell.s.borderWidth = borderWidthFrom(s.border);
            }
            if (s.numFmt) {
              const parsed = parseNumFmt(s.numFmt);
              if (parsed) {
                cell.s.fmt = parsed.fmt;
                cell.s.decimals = parsed.decimals;
              }
            }
          }

          sheet.cells[address] = cell;
        }
      }

      // 列宽 / 行高
      if (Array.isArray(xws['!cols'])) {
        xws['!cols'].forEach((col, i) => {
          if (col && col.wpx) sheet.colWidths[i] = Math.round(col.wpx);
          else if (col && col.wch) sheet.colWidths[i] = Math.round(col.wch * 7 + 5);
        });
      }
      if (Array.isArray(xws['!rows'])) {
        xws['!rows'].forEach((row, i) => {
          if (row && row.hidden) sheet.hiddenRows.push(i);
          if (row && row.hpx) sheet.rowHeights[i] = Math.round(row.hpx);
        });
      }

      // 合并区域（xlsx 的 !merges，0 基含端点）
      if (Array.isArray(xws['!merges'])) {
        sheet.merges = xws['!merges'].map(m => ({
          r1: m.s.r, c1: m.s.c, r2: m.e.r, c2: m.e.c
        })).filter(m => Number.isFinite(m.r1) && Number.isFinite(m.c1) &&
          Number.isFinite(m.r2) && Number.isFinite(m.c2) &&
          (m.r1 !== m.r2 || m.c1 !== m.c2));
      }

      // 应用从 styles.xml 解析出的完整样式（字体/对齐/边框等）。
      // decimals / borderWidth 为空时不覆盖前面从 xc.s 读到的精确值。
      Object.keys(extraStyles).forEach(key => {
        const prefix = name + '!';
        if (key.indexOf(prefix) !== 0) return;
        const address = key.slice(prefix.length);
        const target = sheet.cells[address] || M.createCell();
        const patch = Object.assign({}, extraStyles[key]);
        if (patch.decimals === undefined || patch.decimals === null) delete patch.decimals;
        if (!patch.borderWidth) delete patch.borderWidth;
        Object.assign(target.s, patch);
        sheet.cells[address] = target;
      });

      sheet.rowCount = Math.max(100, range.e.r + 5);
      sheet.colCount = Math.max(26, range.e.c + 2);
      return sheet;
    });

    wb.active = 0;
    return wb;
  }

  /**
   * 从 ArrayBuffer 导入（xlsx 或 csv 均可让 XLSX 自动识别）
   * @param {ArrayBuffer} buffer
   * @param {string} fileName 用于判断扩展名
   */
  function readArrayBuffer(buffer, fileName, styleMap) {
    if (!XLSX) throw new Error('表格解析库未加载：src/vendor/xlsx.min.js');

    // JSON：本程序定义的轻量数据交换格式（保留公式文本）
    if (/\.json$/i.test(fileName || '')) {
      return fromJSON(new TextDecoder('utf-8').decode(new Uint8Array(buffer)));
    }

    // TXT：制表符分隔的纯文本
    if (/\.txt$/i.test(fileName || '')) {
      const wb = new M.Workbook();
      const text = new TextDecoder('utf-8').decode(new Uint8Array(buffer));
      const lines = text.replace(/^\ufeff/, '').split(/\r?\n/).filter((x, i, arr) => x !== '' || i < arr.length - 1);
      const sheet = wb.sheets[0];
      lines.forEach((line, r) => {
        line.split('\t').forEach((value, c) => {
          if (value === '') return;
          sheet.setValue(r, c, value);
        });
      });
      return wb;
    }

    // CSV 优先按 UTF-8 解码；失败则按 GBK（国内 Excel 常见编码）
    if (/\.csv$/i.test(fileName || '')) {
      let text = '';
      const bytes = new Uint8Array(buffer);
      try {
        text = new TextDecoder('utf-8', { fatal: true }).decode(bytes);
      } catch (err) {
        try {
          text = new TextDecoder('gbk').decode(bytes);
        } catch (err2) {
          text = new TextDecoder('utf-8').decode(bytes);
        }
      }
      return fromXLSX(XLSX.read(text, { type: 'string' }), styleMap);
    }

    return fromXLSX(XLSX.read(buffer, { type: 'array', cellStyles: true }), styleMap);
  }

  /** 从本地路径导入 */
  async function readPath(filePath) {
    const result = await global.api.readFile(filePath);
    if (!result.ok) throw new Error(result.error);
    const buffer = base64ToArrayBuffer(result.data);

    // 补全字体/对齐/边框等样式（开源版库本身不读这些）
    let styleMap = null;
    if (global.api && typeof global.api.readStyles === 'function' && /\.xlsx?$/i.test(filePath)) {
      const styleResult = await global.api.readStyles(filePath);
      if (styleResult && styleResult.ok) styleMap = styleResult.data;
    }

    const wb = readArrayBuffer(buffer, filePath, styleMap);
    wb.filePath = filePath;
    return wb;
  }

  /* ---------------------------------------------------------------- */
  /* 导出：本程序工作簿 -> XLSX / CSV                                   */
  /* ---------------------------------------------------------------- */

  function usedExtent(sheet) {
    let maxR = -1, maxC = -1;
    Object.keys(sheet.cells).forEach(address => {
      const p = M.parseAddr(address);
      if (!p) return;
      const cell = sheet.cells[address];
      if (!cell || cell.v === '') return;
      if (p.row > maxR) maxR = p.row;
      if (p.col > maxC) maxC = p.col;
    });
    // 合并区域也要落在导出的使用范围内，否则 Excel 打开会警告
    (sheet.merges || []).forEach(m => {
      if (m.r2 > maxR) maxR = m.r2;
      if (m.c2 > maxC) maxC = m.c2;
    });
    return { rows: Math.max(1, maxR + 1), cols: Math.max(1, maxC + 1) };
  }

  /** 显示值：数字保留精度，其他转字符串 */
  function displayValue(value) {
    if (value === null || value === undefined) return '';
    if (typeof value === 'number') return value;
    if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
    if (global.FormulaEngine && global.FormulaEngine.isError(value)) return String(value);
    return String(value);
  }

  function buildXLSX(wb, evalMap) {
    const xbook = XLSX.utils.book_new();

    wb.sheets.forEach(sheet => {
      const extent = usedExtent(sheet);
      const aoa = [];
      for (let r = 0; r < extent.rows; r++) {
        const row = [];
        for (let c = 0; c < extent.cols; c++) {
          const cell = sheet.cell(r, c, false);
          const raw = cell ? cell.v : '';
          if (typeof raw === 'string' && raw.charAt(0) === '=') {
            const computed = evalMap[sheet.name + '!' + M.addr(r, c)];
            row.push(displayValue(computed));
          } else {
            row.push(raw);
          }
        }
        aoa.push(row);
      }

      const ws = XLSX.utils.aoa_to_sheet(aoa, { cellStyles: true });

      // 写回公式与样式
      for (let r = 0; r < extent.rows; r++) {
        for (let c = 0; c < extent.cols; c++) {
          const address = M.addr(r, c);
          const cell = sheet.cell(r, c, false);
          if (!cell) continue;
          const xc = ws[address] || { t: 's', v: '' };

          if (typeof cell.v === 'string' && cell.v.charAt(0) === '=') {
            const computed = evalMap[sheet.name + '!' + address];
            const numeric = typeof computed === 'number' && isFinite(computed);
            xc.t = numeric ? 'n' : 's';
            xc.v = numeric ? computed : displayValue(computed);
            xc.f = cell.v.slice(1);
          }

          // 只为非空或有自定义样式的单元格写入样式，避免文件膨胀
          const st = cell.s;
          const def = M.defaultStyle();
          const styled = Object.keys(def).some(k => {
            if (k === 'fmt') return st.fmt !== def.fmt;
            if (k === 'border') return st.border !== def.border;
            return st[k] !== def[k];
          });
          if (styled || cell.v !== '') {
            xc.s = {
              font: {
                name: st.font,
                sz: st.size,
                bold: !!st.bold,
                italic: !!st.italic,
                underline: !!st.underline,
                color: { rgb: hexToArgb(st.color) }
              },
              fill: { patternType: 'solid', fgColor: { rgb: hexToArgb(st.bg) } },
              alignment: {
                horizontal: st.align,
                vertical: toXlsxVertical(st.valign)
              },
              numFmt: numFmtFor(st)
            };
            if (st.border) {
              const bw = M.BORDER_WIDTHS.indexOf(st.borderWidth) >= 0 ? st.borderWidth : 'thin';
              const edge = { style: bw, color: { rgb: bw === 'thin' ? 'FF9AA5B1' : 'FF4B5563' } };
              xc.s.border = { top: edge, bottom: edge, left: edge, right: edge };
            }
            ws[address] = xc;
          }
        }
      }

      // 列宽 / 行高 / 隐藏行
      const cols = [];
      for (let c = 0; c < extent.cols; c++) {
        cols.push({ wpx: sheet.colWidths[c] || 100 });
      }
      ws['!cols'] = cols;

      if (sheet.merges && sheet.merges.length) {
        ws['!merges'] = sheet.merges.map(m => ({
          s: { r: m.r1, c: m.c1 },
          e: { r: m.r2, c: m.c2 }
        }));
      }

      if (sheet.hiddenRows.length) {
        ws['!rows'] = [];
        for (let r = 0; r < extent.rows; r++) {
          if (sheet.hiddenRows.indexOf(r) >= 0) ws['!rows'][r] = { hidden: true };
        }
      }

      // 工作表名限制 31 字符
      const safeName = sheet.name.slice(0, 31) || 'Sheet';
      XLSX.utils.book_append_sheet(xbook, ws, safeName);
    });

    return XLSX.write(xbook, { bookType: 'xlsx', type: 'array', cellStyles: true });
  }

  /** 导出当前工作表为 CSV（带 BOM，Excel 打开中文不乱码） */
  function buildCSV(wb, evalMap, sheetIndex) {
    const sheet = wb.sheets[sheetIndex === undefined ? wb.active : sheetIndex];
    const extent = usedExtent(sheet);
    const aoa = [];
    for (let r = 0; r < extent.rows; r++) {
      const row = [];
      for (let c = 0; c < extent.cols; c++) {
        const cell = sheet.cell(r, c, false);
        const raw = cell ? cell.v : '';
        if (typeof raw === 'string' && raw.charAt(0) === '=') {
          const computed = evalMap[sheet.name + '!' + M.addr(r, c)];
          row.push(displayValue(computed));
        } else {
          row.push(raw);
        }
      }
      aoa.push(row);
    }
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    return '\ufeff' + XLSX.utils.sheet_to_csv(ws, { FS: ',', RS: '\r\n' });
  }

  /**
   * 导出为 JSON 数据交换格式。
   * 公式单元格保留原始公式（以 = 开头），普通单元格写入计算结果。
   */
  function buildJSON(wb, evalMap) {
    const payload = {
      format: 'LocalSheet/1.0',
      exportedAt: new Date().toISOString(),
      sheets: wb.sheets.map(sheet => {
        const extent = usedExtent(sheet);
        const data = [];
        for (let r = 0; r < extent.rows; r++) {
          const row = [];
          for (let c = 0; c < extent.cols; c++) {
            const cell = sheet.cell(r, c, false);
            const raw = cell ? cell.v : '';
            if (typeof raw === 'string' && raw.charAt(0) === '=') {
              row.push(raw);
            } else {
              const computed = evalMap[sheet.name + '!' + M.addr(r, c)];
              row.push(computed === undefined ? raw : displayValue(computed));
            }
          }
          data.push(row);
        }
        return { name: sheet.name, data };
      })
    };
    return JSON.stringify(payload, null, 2);
  }

  /** 从 JSON 数据交换格式导入 */
  function fromJSON(text) {
    const wb = new M.Workbook();
    const obj = JSON.parse(text);
    if (!obj || !Array.isArray(obj.sheets) || !obj.sheets.length) return wb;
    wb.sheets = obj.sheets.map((item, index) => {
      const sheet = new M.Sheet(item.name || ('Sheet' + (index + 1)));
      if (Array.isArray(item.data)) {
        item.data.forEach((row, r) => {
          if (!Array.isArray(row)) return;
          row.forEach((value, c) => {
            if (value === null || value === undefined || value === '') return;
            sheet.setValue(r, c, value);
          });
        });
      }
      sheet.rowCount = Math.max(100, sheet.dataRange().r2 + 5);
      sheet.colCount = Math.max(26, sheet.dataRange().c2 + 2);
      return sheet;
    });
    wb.active = 0;
    return wb;
  }

  /** 导出当前工作表为制表符分隔 TXT */
  function buildTXT(wb, evalMap, sheetIndex) {
    const sheet = wb.sheets[sheetIndex === undefined ? wb.active : sheetIndex];
    const extent = usedExtent(sheet);
    const lines = [];
    for (let r = 0; r < extent.rows; r++) {
      const row = [];
      for (let c = 0; c < extent.cols; c++) {
        const cell = sheet.cell(r, c, false);
        const raw = cell ? cell.v : '';
        if (typeof raw === 'string' && raw.charAt(0) === '=') {
          const computed = evalMap[sheet.name + '!' + M.addr(r, c)];
          row.push(computed === undefined ? '' : String(computed));
        } else {
          row.push(raw === null || raw === undefined ? '' : String(raw));
        }
      }
      lines.push(row.join('\t'));
    }
    return '\ufeff' + lines.join('\r\n');
  }

  /** 把 ArrayBuffer 保存到本地路径 */
  async function saveBuffer(filePath, buffer) {
    if (!global.api) throw new Error('当前环境不支持写文件，请在桌面程序中使用');
    return global.api.writeFile(filePath, arrayBufferToBase64(buffer));
  }

  /** 把文本保存到本地路径 */
  async function saveText(filePath, text) {
    const bytes = new TextEncoder().encode(text);
    return saveBuffer(filePath, bytes.buffer);
  }

  global.FileIO = {
    readArrayBuffer,
    readPath,
    buildXLSX,
    buildCSV,
    buildJSON,
    fromJSON,
    buildTXT,
    saveBuffer,
    saveText,
    arrayBufferToBase64,
    base64ToArrayBuffer
  };

})(window);
