/**
 * make-icon.js —— 由 build/icon-source.jpg（桌面 1.jpg）生成 Windows 图标
 * ------------------------------------------------------------
 * 纯 Node 实现：
 *   - 解码 JPEG 使用 build/vendor/jpeg-js（BSD-3-Clause，纯 JS、仅构建期使用）；
 *   - 缩放与 PNG 封装使用 Node 内置模块，不引入任何付费或网络依赖。
 * 运行：npm run icon
 */

'use strict';

const fs = require('fs');
const path = require('path');
const zlib = require('zlib');
const jpeg = require('./vendor/jpeg-js');

const SIZE = 256;
const source = path.join(__dirname, 'icon-source.jpg');
const output = path.join(__dirname, 'icon.ico');

/* --- CRC32（PNG 校验用） --- */
const crcTable = (() => {
  const table = new Int32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
    table[n] = c;
  }
  return table;
})();

function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) c = crcTable[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

function chunk(type, data) {
  const len = Buffer.alloc(4);
  len.writeUInt32BE(data.length, 0);
  const typeBuf = Buffer.from(type, 'ascii');
  const crc = Buffer.alloc(4);
  crc.writeUInt32BE(crc32(Buffer.concat([typeBuf, data])), 0);
  return Buffer.concat([len, typeBuf, data, crc]);
}

/** 等比裁剪 + 盒式缩放：把源图居中裁成正方形再缩放到 256x256 */
function makePixels() {
  if (!fs.existsSync(source)) throw new Error('找不到图标源图：' + source);
  const img = jpeg.decode(fs.readFileSync(source), { useTArray: true, formatAsRGBA: true });
  const side = Math.min(img.width, img.height);
  const sx = Math.floor((img.width - side) / 2);
  const sy = Math.floor((img.height - side) / 2);

  const raw = Buffer.alloc(SIZE * (1 + SIZE * 4));
  for (let y = 0; y < SIZE; y++) {
    const rowStart = y * (1 + SIZE * 4);
    raw[rowStart] = 0; // PNG filter: none
    const y0 = sy + Math.floor(y * side / SIZE);
    const y1 = Math.min(sy + side, sy + Math.floor((y + 1) * side / SIZE) + 1);
    for (let x = 0; x < SIZE; x++) {
      const x0 = sx + Math.floor(x * side / SIZE);
      const x1 = Math.min(sx + side, sx + Math.floor((x + 1) * side / SIZE) + 1);
      let r = 0, g = 0, b = 0, a = 0, n = 0;
      for (let yy = y0; yy < y1; yy++) {
        for (let xx = x0; xx < x1; xx++) {
          const p = (yy * img.width + xx) * 4;
          r += img.data[p]; g += img.data[p + 1]; b += img.data[p + 2]; a += img.data[p + 3];
          n++;
        }
      }
      if (!n) continue;
      const q = rowStart + 1 + x * 4;
      raw[q] = Math.round(r / n);
      raw[q + 1] = Math.round(g / n);
      raw[q + 2] = Math.round(b / n);
      raw[q + 3] = Math.round(a / n);
    }
  }
  return raw;
}

/** 生成 PNG */
function makePNG() {
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(SIZE, 0);
  ihdr.writeUInt32BE(SIZE, 4);
  ihdr[8] = 8;  // bit depth
  ihdr[9] = 6;  // RGBA
  ihdr[10] = 0; // compression
  ihdr[11] = 0; // filter
  ihdr[12] = 0; // interlace

  const idat = zlib.deflateSync(makePixels(), { level: 9 });
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk('IHDR', ihdr),
    chunk('IDAT', idat),
    chunk('IEND', Buffer.alloc(0))
  ]);
}

/** 封装为 ICO（Windows 支持 ICO 内嵌 PNG） */
function makeICO(png) {
  const header = Buffer.alloc(6);
  header.writeUInt16LE(0, 0);
  header.writeUInt16LE(1, 2);
  header.writeUInt16LE(1, 4);

  const entry = Buffer.alloc(16);
  entry[0] = 0;  // 256 像素
  entry[1] = 0;
  entry[2] = 0;
  entry[3] = 0;
  entry.writeUInt16LE(1, 4);
  entry.writeUInt16LE(32, 6);
  entry.writeUInt32LE(png.length, 8);
  entry.writeUInt32LE(22, 12);

  return Buffer.concat([header, entry, png]);
}

const png = makePNG();
fs.mkdirSync(path.dirname(output), { recursive: true });
fs.writeFileSync(output, makeICO(png));
console.log('已由 ' + source + ' 生成图标：' + output + ' (' + fs.statSync(output).size + ' 字节)');
