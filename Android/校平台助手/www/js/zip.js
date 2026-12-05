/*!
 * zip.js —— 零依赖 ZIP 读写（STORE 写入 / DEFLATE 解压）
 * 用于在手机浏览器本地解析 .xlsx、生成 .xlsx / .docx / .zip
 * 无任何网络请求，无第三方库。
 */
(function (global) {
  'use strict';

  /* ----------------------------- CRC32 ----------------------------- */
  var CRC_TABLE = (function () {
    var table = new Uint32Array(256);
    for (var i = 0; i < 256; i++) {
      var c = i;
      for (var k = 0; k < 8; k++) {
        c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
      }
      table[i] = c >>> 0;
    }
    return table;
  })();

  function crc32(bytes, seed) {
    var crc = (seed || 0) ^ 0xFFFFFFFF;
    for (var i = 0; i < bytes.length; i++) {
      crc = CRC_TABLE[(crc ^ bytes[i]) & 0xFF] ^ (crc >>> 8);
    }
    return (crc ^ 0xFFFFFFFF) >>> 0;
  }

  /* --------------------------- UTF-8 编解码 --------------------------- */
  var encoder = new TextEncoder();
  var decoder = new TextDecoder('utf-8');
  function utf8Encode(str) { return encoder.encode(str); }
  function utf8Decode(bytes) { return decoder.decode(bytes); }

  /* ------------------------- DEFLATE 解压核心 ------------------------- */
  var LENGTH_BASE = [3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31,
    35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258];
  var LENGTH_EXTRA = [0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2,
    3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0];
  var DIST_BASE = [1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193,
    257, 385, 513, 769, 1025, 1537, 2049, 3073, 4097, 6145, 8193, 12289, 16385, 24577];
  var DIST_EXTRA = [0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6,
    7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13];
  var CLEN_ORDER = [16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15];

  function buildHuffman(lengths) {
    var counts = new Uint16Array(16);
    var symbols = new Uint16Array(lengths.length);
    var i;
    for (i = 0; i < lengths.length; i++) counts[lengths[i]]++;
    counts[0] = 0;
    var offsets = new Uint16Array(16);
    for (i = 1; i < 16; i++) offsets[i] = offsets[i - 1] + counts[i - 1];
    for (i = 0; i < lengths.length; i++) {
      if (lengths[i]) symbols[offsets[lengths[i]]++] = i;
    }
    return { counts: counts, symbols: symbols };
  }

  function inflateRaw(input) {
    var pos = 0;
    var bitBuf = 0;
    var bitCnt = 0;
    var out = new Uint8Array(Math.max(1024, input.length * 3));
    var outPos = 0;

    function ensure(n) {
      if (outPos + n <= out.length) return;
      var cap = out.length * 2;
      while (cap < outPos + n) cap *= 2;
      var next = new Uint8Array(cap);
      next.set(out.subarray(0, outPos));
      out = next;
    }

    function bits(n) {
      while (bitCnt < n) {
        if (pos >= input.length) throw new Error('压缩数据不完整');
        bitBuf |= input[pos++] << bitCnt;
        bitCnt += 8;
      }
      var value = bitBuf & ((1 << n) - 1);
      bitBuf >>>= n;
      bitCnt -= n;
      return value;
    }

    function decode(tree) {
      var code = 0;
      var first = 0;
      var index = 0;
      for (var len = 1; len < 16; len++) {
        code |= bits(1);
        var count = tree.counts[len];
        if (code - first < count) return tree.symbols[index + (code - first)];
        index += count;
        first = (first + count) << 1;
        code <<= 1;
      }
      throw new Error('无效的霍夫曼编码');
    }

    var fixedLit = null;
    var fixedDist = null;
    function getFixed() {
      if (fixedLit) return;
      var lit = new Uint8Array(288);
      var i;
      for (i = 0; i < 144; i++) lit[i] = 8;
      for (i = 144; i < 256; i++) lit[i] = 9;
      for (i = 256; i < 280; i++) lit[i] = 7;
      for (i = 280; i < 288; i++) lit[i] = 8;
      fixedLit = buildHuffman(lit);
      var dist = new Uint8Array(32);
      for (i = 0; i < 32; i++) dist[i] = 5;
      fixedDist = buildHuffman(dist);
    }

    var last = 0;
    while (!last) {
      last = bits(1);
      var type = bits(2);
      if (type === 0) {
        bitBuf = 0;
        bitCnt = 0;
        if (pos + 4 > input.length) throw new Error('压缩数据不完整');
        var len = input[pos] | (input[pos + 1] << 8);
        var nlen = input[pos + 2] | (input[pos + 3] << 8);
        pos += 4;
        if ((len ^ 0xFFFF) !== nlen) throw new Error('存储块长度校验失败');
        if (pos + len > input.length) throw new Error('压缩数据不完整');
        ensure(len);
        out.set(input.subarray(pos, pos + len), outPos);
        outPos += len;
        pos += len;
        continue;
      }
      var litTree, distTree;
      if (type === 1) {
        getFixed();
        litTree = fixedLit;
        distTree = fixedDist;
      } else if (type === 2) {
        var hlit = bits(5) + 257;
        var hdist = bits(5) + 1;
        var hclen = bits(4) + 4;
        var clens = new Uint8Array(19);
        for (var c = 0; c < hclen; c++) clens[CLEN_ORDER[c]] = bits(3);
        var clTree = buildHuffman(clens);
        var lengths = new Uint8Array(hlit + hdist);
        var n = 0;
        while (n < hlit + hdist) {
          var sym = decode(clTree);
          if (sym < 16) {
            lengths[n++] = sym;
          } else {
            var repeat, value;
            if (sym === 16) {
              if (n === 0) throw new Error('重复码缺少前值');
              value = lengths[n - 1];
              repeat = 3 + bits(2);
            } else if (sym === 17) {
              value = 0;
              repeat = 3 + bits(3);
            } else {
              value = 0;
              repeat = 11 + bits(7);
            }
            if (n + repeat > hlit + hdist) throw new Error('码长数量越界');
            while (repeat--) lengths[n++] = value;
          }
        }
        litTree = buildHuffman(lengths.subarray(0, hlit));
        distTree = buildHuffman(lengths.subarray(hlit));
      } else {
        throw new Error('不支持的压缩块类型');
      }

      for (;;) {
        var symbol = decode(litTree);
        if (symbol < 256) {
          ensure(1);
          out[outPos++] = symbol;
        } else if (symbol === 256) {
          break;
        } else {
          var li = symbol - 257;
          if (li >= LENGTH_BASE.length) throw new Error('无效的长度码');
          var length = LENGTH_BASE[li] + (LENGTH_EXTRA[li] ? bits(LENGTH_EXTRA[li]) : 0);
          var dsym = decode(distTree);
          if (dsym >= DIST_BASE.length) throw new Error('无效的距离码');
          var distance = DIST_BASE[dsym] + (DIST_EXTRA[dsym] ? bits(DIST_EXTRA[dsym]) : 0);
          if (distance > outPos) throw new Error('距离超出已解压数据');
          ensure(length);
          var from = outPos - distance;
          for (var k = 0; k < length; k++) out[outPos++] = out[from + k];
        }
      }
    }
    return out.subarray(0, outPos);
  }

  /* ----------------------------- ZIP 读取 ----------------------------- */
  function findEOCD(bytes) {
    var min = Math.max(0, bytes.length - 22 - 0xFFFF);
    for (var i = bytes.length - 22; i >= min; i--) {
      if (bytes[i] === 0x50 && bytes[i + 1] === 0x4B &&
          bytes[i + 2] === 0x05 && bytes[i + 3] === 0x06) {
        return i;
      }
    }
    return -1;
  }

  function unzip(buffer) {
    var bytes = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
    var eocd = findEOCD(bytes);
    if (eocd < 0) throw new Error('不是有效的 ZIP/XLSX 文件');
    var view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    var total = view.getUint16(eocd + 10, true);
    var cdSize = view.getUint32(eocd + 12, true);
    var cdOffset = view.getUint32(eocd + 16, true);
    if (total === 0xFFFF || cdOffset === 0xFFFFFFFF) {
      throw new Error('暂不支持 ZIP64 格式');
    }
    if (cdOffset + cdSize > bytes.length) throw new Error('ZIP 目录越界');

    var files = new Map();
    var p = cdOffset;
    for (var i = 0; i < total; i++) {
      if (view.getUint32(p, true) !== 0x02014B50) throw new Error('ZIP 目录损坏');
      var flags = view.getUint16(p + 8, true);
      var method = view.getUint16(p + 10, true);
      var compSize = view.getUint32(p + 20, true);
      var uncompSize = view.getUint32(p + 24, true);
      var nameLen = view.getUint16(p + 28, true);
      var extraLen = view.getUint16(p + 30, true);
      var commentLen = view.getUint16(p + 32, true);
      var localOffset = view.getUint32(p + 42, true);
      var name = utf8Decode(bytes.subarray(p + 46, p + 46 + nameLen));
      p += 46 + nameLen + extraLen + commentLen;

      if (view.getUint32(localOffset, true) !== 0x04034B50) throw new Error('ZIP 本地头损坏');
      var lNameLen = view.getUint16(localOffset + 26, true);
      var lExtraLen = view.getUint16(localOffset + 28, true);
      var dataStart = localOffset + 30 + lNameLen + lExtraLen;
      var raw = bytes.subarray(dataStart, dataStart + compSize);
      var data;
      if (method === 0) {
        data = raw.slice();
      } else if (method === 8) {
        data = inflateRaw(raw);
      } else {
        throw new Error('不支持的压缩方式：' + method);
      }
      if (uncompSize && data.length !== uncompSize) {
        throw new Error('解压长度不匹配：' + name);
      }
      if (flags & 0x0001) throw new Error('不支持加密的压缩包');
      files.set(name, data);
    }
    return {
      files: files,
      names: Array.from(files.keys()),
      has: function (name) { return files.has(name); },
      get: function (name) { return files.get(name); },
      text: function (name) {
        var data = files.get(name);
        return data ? utf8Decode(data) : '';
      }
    };
  }

  /* ----------------------------- ZIP 写入 ----------------------------- */
  function dosDateTime(date) {
    var d = date || new Date();
    var time = ((d.getHours() & 0x1F) << 11) | ((d.getMinutes() & 0x3F) << 5) | ((d.getSeconds() / 2) & 0x1F);
    var day = (((d.getFullYear() - 1980) & 0x7F) << 9) | (((d.getMonth() + 1) & 0x0F) << 5) | (d.getDate() & 0x1F);
    return { time: time, date: day };
  }

  function zip(entries, options) {
    var opts = options || {};
    var now = dosDateTime(opts.date);
    var localParts = [];
    var centralParts = [];
    var offset = 0;

    entries.forEach(function (entry) {
      var nameBytes = utf8Encode(entry.name);
      var data = entry.data instanceof Uint8Array ? entry.data : new Uint8Array(entry.data);
      var crc = crc32(data);
      var local = new Uint8Array(30 + nameBytes.length);
      var lv = new DataView(local.buffer);
      lv.setUint32(0, 0x04034B50, true);
      lv.setUint16(4, 20, true);
      lv.setUint16(6, 0x0800, true);
      lv.setUint16(8, 0, true);
      lv.setUint16(10, now.time, true);
      lv.setUint16(12, now.date, true);
      lv.setUint32(14, crc, true);
      lv.setUint32(18, data.length, true);
      lv.setUint32(22, data.length, true);
      lv.setUint16(26, nameBytes.length, true);
      lv.setUint16(28, 0, true);
      local.set(nameBytes, 30);

      var central = new Uint8Array(46 + nameBytes.length);
      var cv = new DataView(central.buffer);
      cv.setUint32(0, 0x02014B50, true);
      cv.setUint16(4, 20, true);
      cv.setUint16(6, 20, true);
      cv.setUint16(8, 0x0800, true);
      cv.setUint16(10, 0, true);
      cv.setUint16(12, now.time, true);
      cv.setUint16(14, now.date, true);
      cv.setUint32(16, crc, true);
      cv.setUint32(20, data.length, true);
      cv.setUint32(24, data.length, true);
      cv.setUint16(28, nameBytes.length, true);
      cv.setUint16(30, 0, true);
      cv.setUint16(32, 0, true);
      cv.setUint16(34, 0, true);
      cv.setUint16(36, 0, true);
      cv.setUint32(38, 0, true);
      cv.setUint32(42, offset, true);
      central.set(nameBytes, 46);

      localParts.push(local, data);
      centralParts.push(central);
      offset += local.length + data.length;
    });

    var centralSize = centralParts.reduce(function (sum, part) { return sum + part.length; }, 0);
    var eocd = new Uint8Array(22);
    var ev = new DataView(eocd.buffer);
    ev.setUint32(0, 0x06054B50, true);
    ev.setUint16(4, 0, true);
    ev.setUint16(6, 0, true);
    ev.setUint16(8, entries.length, true);
    ev.setUint16(10, entries.length, true);
    ev.setUint32(12, centralSize, true);
    ev.setUint32(16, offset, true);
    ev.setUint16(20, 0, true);

    var total = offset + centralSize + 22;
    var result = new Uint8Array(total);
    var cursor = 0;
    localParts.concat(centralParts, [eocd]).forEach(function (part) {
      result.set(part, cursor);
      cursor += part.length;
    });
    return result;
  }

  var api = {
    crc32: crc32,
    inflateRaw: inflateRaw,
    unzip: unzip,
    zip: zip,
    utf8Encode: utf8Encode,
    utf8Decode: utf8Decode
  };

  global.ZipUtil = api;
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
})(typeof globalThis !== 'undefined' ? globalThis : this);
