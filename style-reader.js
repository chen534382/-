/**
 * style-reader.js —— 轻量 xlsx 样式读取器（仅主进程使用）
 * ------------------------------------------------------------
 * 背景：xlsx-js-style 开源版可以“写入”完整样式，但“读取”时只暴露
 * 填充色和数字格式。为了让本程序重新打开自己保存的 xlsx 时不丢样式，
 * 这里直接解析 xlsx 内部的 styles.xml 与 sheetN.xml。
 *
 * 实现完全基于 Node 内置模块（fs / zlib），不引入任何新依赖。
 * xlsx 本质是 zip 包，这里只实现读取所需的最小 zip 解析。
 */

'use strict';

const fs = require('fs');
const zlib = require('zlib');

/* ------------------------------------------------------------------ */
/* 最小 ZIP 读取                                                       */
/* ------------------------------------------------------------------ */

/** 从 buffer 中取出所有 zip 条目：{ name, data:Buffer } */
function unzip(buffer) {
  const entries = [];
  let eocd = -1;
  // 从末尾往前找 EOCD 签名 0x06054b50
  for (let i = buffer.length - 22; i >= Math.max(0, buffer.length - 66000); i--) {
    if (buffer.readUInt32LE(i) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) throw new Error('不是有效的 xlsx(zip) 文件');

  const count = buffer.readUInt16LE(eocd + 10);
  let pos = buffer.readUInt32LE(eocd + 16);

  for (let i = 0; i < count; i++) {
    if (buffer.readUInt32LE(pos) !== 0x02014b50) break;
    const method = buffer.readUInt16LE(pos + 10);
    const compSize = buffer.readUInt32LE(pos + 20);
    const nameLen = buffer.readUInt16LE(pos + 28);
    const extraLen = buffer.readUInt16LE(pos + 30);
    const commentLen = buffer.readUInt16LE(pos + 32);
    const localOffset = buffer.readUInt32LE(pos + 42);
    const name = buffer.toString('utf8', pos + 46, pos + 46 + nameLen);

    const lNameLen = buffer.readUInt16LE(localOffset + 26);
    const lExtraLen = buffer.readUInt16LE(localOffset + 28);
    const dataStart = localOffset + 30 + lNameLen + lExtraLen;
    const compressed = buffer.subarray(dataStart, dataStart + compSize);
    let data = compressed;
    if (method === 8) data = zlib.inflateRawSync(compressed);

    entries.push({ name, data });
    pos += 46 + nameLen + extraLen + commentLen;
  }
  return entries;
}

function decodeEntities(text) {
  return String(text || '')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
}

function attr(tag, name) {
  const m = new RegExp('\\b' + name + '="([^"]*)"').exec(tag);
  return m ? m[1] : null;
}

/* ------------------------------------------------------------------ */
/* styles.xml 解析                                                     */
/* ------------------------------------------------------------------ */

/** #rrggbb / rrggbb -> #rrggbb */
function normalizeColor(rgb) {
  if (!rgb) return null;
  let h = String(rgb).toUpperCase();
  if (h.length === 8) h = h.slice(2);
  if (h.length === 6 && /^[0-9A-F]+$/.test(h)) return '#' + h.toLowerCase();
  if (h.length === 3 && /^[0-9A-F]+$/.test(h)) {
    return '#' + h.split('').map(x => x + x).join('').toLowerCase();
  }
  return null;
}

function parseStyles(xml) {
  const result = { fonts: [], fills: [], borders: [], xfs: [], formats: {} };

  // 自定义数字格式
  const fmtRe = /<numFmt\b[^>]*>/g;
  let m;
  while ((m = fmtRe.exec(xml)) !== null) {
    const id = attr(m[0], 'numFmtId');
    const code = attr(m[0], 'formatCode');
    if (id !== null && code !== null) result.formats[id] = decodeEntities(code);
  }

  const section = (tag) => {
    const re = new RegExp('<' + tag + '\\b[^>]*>([\\s\\S]*?)</' + tag + '>');
    const found = re.exec(xml);
    return found ? found[1] : '';
  };

  /* 字体 */
  const fontsXml = section('fonts');
  const fontRe = /<font\b[^>]*>([\s\S]*?)<\/font>|<font\b[^>]*\/>/g;
  while ((m = fontRe.exec(fontsXml)) !== null) {
    const body = m[1] || '';
    const sz = /<sz\b[^>]*val="([\d.]+)"/.exec(body);
    const name = /<name\b[^>]*val="([^"]*)"/.exec(body);
    const color = /<color\b[^>]*rgb="([^"]*)"/.exec(body);
    result.fonts.push({
      size: sz ? Math.round(Number(sz[1])) : 11,
      font: name ? decodeEntities(name[1]) : 'Microsoft YaHei',
      color: color ? normalizeColor(color[1]) : '#1f2733',
      bold: /<b\b[^>]*\/?>/.test(body),
      italic: /<i\b[^>]*\/?>/.test(body),
      underline: /<u\b[^>]*\/?>/.test(body)
    });
  }

  /* 填充 */
  const fillsXml = section('fills');
  const fillRe = /<fill\b[^>]*>([\s\S]*?)<\/fill>|<fill\b[^>]*\/>/g;
  while ((m = fillRe.exec(fillsXml)) !== null) {
    const body = m[1] || '';
    const solid = /<patternFill\b[^>]*patternType="solid"/.test(body);
    const fg = /<fgColor\b[^>]*rgb="([^"]*)"/.exec(body);
    result.fills.push({
      bg: solid && fg ? normalizeColor(fg[1]) : '#ffffff'
    });
  }

  /* 边框 */
  const bordersXml = section('borders');
  const borderRe = /<border\b[^>]*>([\s\S]*?)<\/border>|<border\b[^>]*\/>/g;
  while ((m = borderRe.exec(bordersXml)) !== null) {
    const body = m[1] || '';
    const found = /<(?:left|right|top|bottom)\b[^>]*style="([^"]+)"/.exec(body);
    let line = false;
    if (found && found[1] !== 'none') {
      const style = found[1].toLowerCase();
      line = style === 'thick' ? 'thick'
        : (style === 'medium' || style === 'double' ? 'medium' : 'thin');
    }
    result.borders.push(line);
  }

  /* 单元格格式 XF */
  const xfsXml = section('cellXfs');
  const xfRe = /<xf\b[^>]*>/g;
  while ((m = xfRe.exec(xfsXml)) !== null) {
    const tag = m[0];
    // 向上看一下最近的 </xf>，alignment 通常在 self-closing 或成对标签中
    let alignBody = '';
    if (!/\/>$/.test(tag)) {
      const end = xfsXml.indexOf('</xf>', m.index);
      alignBody = end > m.index ? xfsXml.slice(m.index, end) : '';
    }
    const align = /<alignment\b[^>]*>/.exec(alignBody || tag);
    const horizontal = align ? attr(align[0], 'horizontal') : null;
    const vertical = align ? attr(align[0], 'vertical') : null;
    result.xfs.push({
      numFmtId: attr(tag, 'numFmtId'),
      fontId: attr(tag, 'fontId'),
      fillId: attr(tag, 'fillId'),
      borderId: attr(tag, 'borderId'),
      align: horizontal === 'right' ? 'right' : (horizontal === 'center' ? 'center' : 'left'),
      valign: vertical === 'top' ? 'top' : (vertical === 'bottom' ? 'bottom' : 'middle')
    });
  }

  return result;
}

/** 内置 numFmtId 的常见数字格式 */
const BUILTIN_FORMATS = {
  '0': 'General', '1': '0', '2': '0.00', '3': '#,##0', '4': '#,##0.00',
  '9': '0%', '10': '0.00%'
};

/** 数字格式 -> 本程序的格式标识 */
function mapFormat(styles, id) {
  if (id === null || id === undefined) return 'general';
  const code = styles.formats[id] || BUILTIN_FORMATS[String(id)];
  if (!code) return 'general';
  if (code.indexOf('¥') >= 0 || code.indexOf('$') >= 0) return 'currency';
  if (code.indexOf('%') >= 0) return 'percent';
  if (/^[#,0.]+$/.test(code)) return 'number';
  return 'general';
}

/** 数字格式 -> 小数位数（null 表示跟随格式默认） */
function mapDecimals(styles, id) {
  if (id === null || id === undefined) return null;
  const code = styles.formats[id] || BUILTIN_FORMATS[String(id)];
  if (!code || code === 'General' || code === '@') return null;
  const dot = /\.([0#]+)/.exec(code);
  if (dot) return (dot[1].match(/0/g) || []).length;
  if (/^[#,0.]+$/.test(code) || /^0%$/.test(code)) return 0;
  return null;
}

/** 由 XF 索引得到本程序样式补丁 */
function styleFromXf(styles, index) {
  const xf = styles.xfs[Number(index)];
  if (!xf) return null;
  const font = styles.fonts[Number(xf.fontId)] || {};
  const fill = styles.fills[Number(xf.fillId)] || {};
  const border = styles.borders[Number(xf.borderId)] || false;
  return {
    font: font.font || 'Microsoft YaHei',
    size: font.size || 11,
    bold: !!font.bold,
    italic: !!font.italic,
    underline: !!font.underline,
    color: font.color || '#1f2733',
    bg: fill.bg || '#ffffff',
    align: xf.align || 'left',
    valign: xf.valign || 'middle',
    border: !!border,
    borderWidth: typeof border === 'string' ? border : 'thin',
    fmt: mapFormat(styles, xf.numFmtId),
    decimals: mapDecimals(styles, xf.numFmtId)
  };
}

/* ------------------------------------------------------------------ */
/* 工作表映射与单元格样式索引                                           */
/* ------------------------------------------------------------------ */

function parseSheetNames(workbookXml, relsXml) {
  const rels = {};
  const relRe = /<Relationship\b[^>]*>/g;
  let m;
  while ((m = relRe.exec(relsXml || '')) !== null) {
    const id = attr(m[0], 'Id');
    const target = attr(m[0], 'Target');
    if (id && target) rels[id] = target.replace(/^\//, '');
  }

  const sheets = [];
  const sheetRe = /<sheet\b[^>]*\/?>/g;
  while ((m = sheetRe.exec(workbookXml || '')) !== null) {
    const name = decodeEntities(attr(m[0], 'name'));
    const rid = attr(m[0], 'r:id');
    let target = rels[rid] || '';
    if (target && target.indexOf('worksheets/') < 0) target = 'xl/worksheets/' + target.split('/').pop();
    if (target && target.indexOf('xl/') !== 0) target = 'xl/' + target;
    if (name) sheets.push({ name, path: target });
  }
  return sheets;
}

/** 从 sheetN.xml 中取 { 地址: 样式索引 } */
function parseCellStyles(sheetXml) {
  const map = {};
  const re = /<c\b[^>]*>/g;
  let m;
  while ((m = re.exec(sheetXml)) !== null) {
    const tag = m[0];
    if (/\/>$/.test(tag)) {
      // 自闭合单元格依然可能有样式
    }
    const ref = attr(tag, 'r');
    const style = attr(tag, 's');
    if (ref && style !== null) map[ref] = Number(style);
  }
  return map;
}

/* ------------------------------------------------------------------ */
/* 对外入口                                                            */
/* ------------------------------------------------------------------ */

/**
 * 读取 xlsx 中所有单元格样式。
 * @param {string} filePath 本地 xlsx 路径
 * @returns {Object} { "工作表名!地址": { 样式补丁 } }
 */
function readStyles(filePath) {
  const buffer = fs.readFileSync(filePath);
  const entries = unzip(buffer);
  const get = name => {
    const found = entries.find(e => e.name === name || e.name === '/' + name);
    return found ? found.data.toString('utf8') : '';
  };

  const stylesXml = get('xl/styles.xml');
  if (!stylesXml) return {};
  const styles = parseStyles(stylesXml);

  const workbookXml = get('xl/workbook.xml');
  const relsXml = get('xl/_rels/workbook.xml.rels');
  const sheets = parseSheetNames(workbookXml, relsXml);

  const result = {};
  sheets.forEach((sheet, i) => {
    let path = sheet.path;
    if (!path) path = 'xl/worksheets/sheet' + (i + 1) + '.xml';
    const xml = get(path);
    if (!xml) return;
    const cellStyles = parseCellStyles(xml);
    Object.keys(cellStyles).forEach(address => {
      const patch = styleFromXf(styles, cellStyles[address]);
      if (patch) result[sheet.name + '!' + address] = patch;
    });
  });

  return result;
}

module.exports = { readStyles };
