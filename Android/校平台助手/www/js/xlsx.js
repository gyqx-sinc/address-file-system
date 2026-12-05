/*!
 * xlsx.js —— 零依赖 .xlsx 读取 / 写入
 * 读取：ZIP + XML（inlineStr / sharedStrings / 数值 / 日期样式 / 合并单元格）
 * 写入：最小 OOXML 包（STORE 压缩），Excel / WPS / 安卓 Office 均可打开
 */
(function (global) {
  'use strict';

  var Zip = (typeof ZipUtil !== 'undefined') ? ZipUtil
    : (typeof require === 'function' ? require('./zip.js') : null);

  /* ----------------------------- XML 工具 ----------------------------- */
  function unescapeXml(text) {
    if (!text) return '';
    return text
      .replace(/&#x([0-9a-fA-F]+);/g, function (_, hex) {
        return String.fromCodePoint(parseInt(hex, 16));
      })
      .replace(/&#(\d+);/g, function (_, dec) {
        return String.fromCodePoint(parseInt(dec, 10));
      })
      .replace(/&lt;/g, '<')
      .replace(/&gt;/g, '>')
      .replace(/&quot;/g, '"')
      .replace(/&apos;/g, "'")
      .replace(/&amp;/g, '&')
      .replace(/_x000D_/g, '\r')
      .replace(/_x000A_/g, '\n')
      .replace(/_x0009_/g, '\t');
  }

  function escapeXml(text) {
    return String(text == null ? '' : text)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function parseAttrs(source) {
    var attrs = {};
    var re = /([A-Za-z_][\w:.-]*)\s*=\s*"([^"]*)"/g;
    var match;
    while ((match = re.exec(source))) attrs[match[1]] = match[2];
    return attrs;
  }

  function collectText(xml) {
    var clean = xml.replace(/<rPh\b[\s\S]*?<\/rPh>/g, '');
    var parts = [];
    var re = /<t\b[^>]*>([\s\S]*?)<\/t>/g;
    var match;
    while ((match = re.exec(clean))) parts.push(unescapeXml(match[1]));
    if (!parts.length) {
      var single = /<t\b[^>]*\/>/.test(clean);
      if (single) return '';
    }
    return parts.join('');
  }

  function columnIndex(ref) {
    var letters = /^([A-Z]+)/.exec(String(ref || '').toUpperCase());
    if (!letters) return -1;
    var value = 0;
    for (var i = 0; i < letters[1].length; i++) {
      value = value * 26 + (letters[1].charCodeAt(i) - 64);
    }
    return value - 1;
  }

  function columnName(index) {
    var name = '';
    var n = index + 1;
    while (n > 0) {
      var rem = (n - 1) % 26;
      name = String.fromCharCode(65 + rem) + name;
      n = Math.floor((n - 1) / 26);
    }
    return name;
  }

  /* ------------------------------ 样式 ------------------------------ */
  var BUILTIN_DATE_FORMATS = {
    14: 1, 15: 1, 16: 1, 17: 1, 18: 1, 19: 1, 20: 1, 21: 1, 22: 1,
    27: 1, 28: 1, 29: 1, 30: 1, 31: 1, 32: 1, 33: 1, 34: 1, 35: 1, 36: 1,
    45: 1, 46: 1, 47: 1, 50: 1, 51: 1, 52: 1, 53: 1, 54: 1, 55: 1, 56: 1, 57: 1, 58: 1
  };

  function isDateFormatCode(code) {
    if (!code) return false;
    var cleaned = String(code)
      .replace(/"[^"]*"/g, '')
      .replace(/\[[^\]]*\]/g, '')
      .replace(/\\./g, '');
    if (/^(h+|m+|s+|0+)$/i.test(cleaned)) return false;
    return /[ymd]/i.test(cleaned);
  }

  function parseStyles(xml) {
    var custom = {};
    var xfFormats = [];
    if (!xml) return { dateStyles: {}, numFormats: custom };
    var numFmtRe = /<numFmt\b([^>]*?)\/?>/g;
    var match;
    while ((match = numFmtRe.exec(xml))) {
      var attrs = parseAttrs(match[1]);
      if (attrs.numFmtId) custom[attrs.numFmtId] = attrs.formatCode || '';
    }
    var xfsBlock = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(xml);
    if (xfsBlock) {
      var xfRe = /<xf\b([^>]*?)(?:\/>|>[\s\S]*?<\/xf>)/g;
      while ((match = xfRe.exec(xfsBlock[1]))) {
        var xfAttrs = parseAttrs(match[1]);
        xfFormats.push(xfAttrs.numFmtId ? parseInt(xfAttrs.numFmtId, 10) : 0);
      }
    }
    var dateStyles = {};
    xfFormats.forEach(function (fmtId, index) {
      if (BUILTIN_DATE_FORMATS[fmtId]) dateStyles[index] = true;
      else if (custom[fmtId] && isDateFormatCode(custom[fmtId])) dateStyles[index] = true;
    });
    return { dateStyles: dateStyles, numFormats: custom };
  }

  function serialToDateText(serial) {
    var ms = Math.round(serial * 86400000);
    var date = new Date(Date.UTC(1899, 11, 30) + ms);
    if (isNaN(date.getTime())) return String(serial);
    var y = date.getUTCFullYear();
    var m = date.getUTCMonth() + 1;
    var d = date.getUTCDate();
    var hh = date.getUTCHours();
    var mm = date.getUTCMinutes();
    var ss = date.getUTCSeconds();
    if (hh || mm || ss) {
      return y + '.' + m + '.' + d + ' ' + pad2(hh) + ':' + pad2(mm);
    }
    return y + '.' + m + '.' + d;
  }

  function pad2(n) { return (n < 10 ? '0' : '') + n; }

  function formatNumber(value) {
    if (!isFinite(value)) return String(value);
    if (Number.isInteger(value)) return String(value);
    var text = String(Number(value.toFixed(10)));
    return text;
  }

  /* ------------------------------ 读取 ------------------------------ */
  function parseSharedStrings(xml) {
    var list = [];
    if (!xml) return list;
    var re = /<si\b[^>]*>([\s\S]*?)<\/si>/g;
    var match;
    while ((match = re.exec(xml))) list.push(collectText(match[1]));
    return list;
  }

  function parseSheet(xml, shared, styles) {
    var rows = [];
    var merges = [];
    var maxCol = 0;
    var sheetData = /<sheetData\b[^>]*>([\s\S]*?)<\/sheetData>/.exec(xml);
    var body = sheetData ? sheetData[1] : xml;
    var rowRe = /<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g;
    var match;
    var nextRow = 0;
    while ((match = rowRe.exec(body))) {
      var rowAttrs = parseAttrs(match[1]);
      var rowIndex = rowAttrs.r ? parseInt(rowAttrs.r, 10) - 1 : nextRow;
      nextRow = rowIndex + 1;
      var cells = [];
      if (match[2]) {
        var cellRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
        var cellMatch;
        var fallbackCol = 0;
        while ((cellMatch = cellRe.exec(match[2]))) {
          var cellAttrs = parseAttrs(cellMatch[1]);
          var col = cellAttrs.r ? columnIndex(cellAttrs.r) : fallbackCol;
          if (col < 0) col = fallbackCol;
          fallbackCol = col + 1;
          var raw = cellMatch[2] || '';
          var type = cellAttrs.t || 'n';
          var value = '';

          if (type === 'inlineStr') {
            var isBlock = /<is\b[^>]*>([\s\S]*?)<\/is>/.exec(raw);
            value = isBlock ? collectText(isBlock[1]) : collectText(raw);
          } else if (type === 's') {
            var idx = /<v\b[^>]*>([\s\S]*?)<\/v>/.exec(raw);
            var sharedIndex = idx ? parseInt(idx[1], 10) : -1;
            value = sharedIndex >= 0 && sharedIndex < shared.length ? shared[sharedIndex] : '';
          } else if (type === 'str') {
            var strVal = /<v\b[^>]*>([\s\S]*?)<\/v>/.exec(raw);
            value = strVal ? unescapeXml(strVal[1]) : '';
          } else if (type === 'b') {
            var boolVal = /<v\b[^>]*>([\s\S]*?)<\/v>/.exec(raw);
            value = boolVal && boolVal[1] === '1' ? 'TRUE' : 'FALSE';
          } else if (type === 'e') {
            value = '';
          } else {
            var numVal = /<v\b[^>]*>([\s\S]*?)<\/v>/.exec(raw);
            if (numVal && numVal[1] !== '') {
              var numeric = parseFloat(numVal[1]);
              var styleIndex = cellAttrs.s ? parseInt(cellAttrs.s, 10) : 0;
              if (isFinite(numeric)) {
                value = styles.dateStyles[styleIndex] ? serialToDateText(numeric) : formatNumber(numeric);
              } else {
                value = unescapeXml(numVal[1]);
              }
            }
          }
          cells[col] = value;
          if (col > maxCol) maxCol = col;
        }
      }
      rows[rowIndex] = cells;
    }

    var mergeRe = /<mergeCell\b[^>]*ref="([^"]+)"/g;
    while ((match = mergeRe.exec(xml))) {
      var bounds = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/i.exec(match[1]);
      if (!bounds) continue;
      merges.push({
        r1: parseInt(bounds[2], 10) - 1,
        c1: columnIndex(bounds[1]),
        r2: parseInt(bounds[4], 10) - 1,
        c2: columnIndex(bounds[3])
      });
    }

    var width = Math.max(maxCol + 1, 1);
    var matrix = [];
    for (var r = 0; r < rows.length; r++) {
      var row = rows[r] || [];
      var out = new Array(width);
      for (var c = 0; c < width; c++) out[c] = row[c] == null ? '' : row[c];
      matrix.push(out);
    }
    return { matrix: matrix, merges: merges };
  }

  function resolveFirstSheet(zip) {
    var workbook = zip.text('xl/workbook.xml');
    var target = '';
    var name = '';
    if (workbook) {
      var sheetMatch = /<sheet\b([^>]*?)\/?>/.exec(workbook);
      if (sheetMatch) {
        var attrs = parseAttrs(sheetMatch[1]);
        name = attrs.name || '';
        var rid = attrs['r:id'] || attrs['relationship:id'] || '';
        if (rid) {
          var rels = zip.text('xl/_rels/workbook.xml.rels');
          var relRe = /<Relationship\b([^>]*?)\/?>/g;
          var relMatch;
          while ((relMatch = relRe.exec(rels || ''))) {
            var relAttrs = parseAttrs(relMatch[1]);
            if (relAttrs.Id === rid) {
              target = relAttrs.Target || '';
              break;
            }
          }
        }
      }
    }
    if (!target) {
      target = zip.names.filter(function (n) { return /^xl\/worksheets\/sheet\d*\.xml$/.test(n); })[0] || '';
    }
    if (target.charAt(0) === '/') target = target.slice(1);
    else if (!/^xl\//.test(target)) target = 'xl/' + target;
    return { path: target, name: name };
  }

  function readXlsx(buffer) {
    var zip = Zip.unzip(buffer);
    var shared = parseSharedStrings(zip.text('xl/sharedStrings.xml'));
    var styles = parseStyles(zip.text('xl/styles.xml'));
    var first = resolveFirstSheet(zip);
    if (!first.path || !zip.has(first.path)) {
      throw new Error('未找到工作表，请确认文件是 .xlsx 格式');
    }
    var sheet = parseSheet(zip.text(first.path), shared, styles);
    return {
      sheetName: first.name || 'Sheet1',
      matrix: sheet.matrix,
      merges: sheet.merges
    };
  }

  /* ---------------------- 合并单元格（竖向）填充 ---------------------- */
  function fillVerticalMerges(matrix, merges) {
    merges.forEach(function (m) {
      if (m.c1 !== m.c2 || m.r2 <= m.r1) return;
      var value = (matrix[m.r1] && matrix[m.r1][m.c1]) || '';
      for (var r = m.r1 + 1; r <= m.r2 && r < matrix.length; r++) {
        if (!matrix[r]) continue;
        if (matrix[r][m.c1] == null || matrix[r][m.c1] === '') matrix[r][m.c1] = value;
      }
    });
    return matrix;
  }

  /* ------------------------------ 写入 ------------------------------ */
  var CONTENT_TYPES = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
    '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
    '</Types>';

  var ROOT_RELS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
    '</Relationships>';

  var WORKBOOK_RELS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
    '</Relationships>';

  var STYLES_XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<fonts count="2">' +
    '<font><sz val="11"/><color theme="1"/><name val="宋体"/><charset val="134"/></font>' +
    '<font><b/><sz val="11"/><color rgb="FF1F3A68"/><name val="宋体"/><charset val="134"/></font>' +
    '</fonts>' +
    '<fills count="2"><fill><patternFill patternType="none"/></fill>' +
    '<fill><patternFill patternType="solid"><fgColor rgb="FFDCE6F1"/><bgColor indexed="64"/></patternFill></fill></fills>' +
    '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border>' +
    '<border><left style="thin"><color rgb="FFB7C4D8"/></left><right style="thin"><color rgb="FFB7C4D8"/></right>' +
    '<top style="thin"><color rgb="FFB7C4D8"/></top><bottom style="thin"><color rgb="FFB7C4D8"/></bottom><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="3">' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
    '<xf numFmtId="0" fontId="1" fillId="1" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">' +
    '<alignment horizontal="center" vertical="center" wrapText="1"/></xf>' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1">' +
    '<alignment vertical="top" wrapText="1"/></xf>' +
    '</cellXfs>' +
    '<cellStyles count="1"><cellStyle name="常规" xfId="0" builtinId="0"/></cellStyles>' +
    '<dxfs count="0"/><tableStyles count="0"/>' +
    '</styleSheet>';

  function sheetXml(rows, options) {
    var opts = options || {};
    var headerRows = opts.headerRows == null ? 1 : opts.headerRows;
    var widths = opts.colWidths || [];
    var maxCols = 0;
    rows.forEach(function (row) { maxCols = Math.max(maxCols, row.length); });
    if (!maxCols) maxCols = 1;
    var lastRef = columnName(maxCols - 1) + Math.max(rows.length, 1);

    var cols = '';
    if (widths.length) {
      cols = '<cols>';
      widths.forEach(function (w, i) {
        cols += '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + w + '" customWidth="1"/>';
      });
      cols += '</cols>';
    }

    var data = '<sheetData>';
    rows.forEach(function (row, r) {
      var style = r < headerRows ? 1 : 2;
      data += '<row r="' + (r + 1) + '">';
      for (var c = 0; c < row.length; c++) {
        var value = row[c];
        if (value == null || value === '') continue;
        var ref = columnName(c) + (r + 1);
        if (typeof value === 'number' && isFinite(value)) {
          data += '<c r="' + ref + '" s="' + style + '"><v>' + value + '</v></c>';
        } else {
          var text = String(value);
          data += '<c r="' + ref + '" s="' + style + '" t="inlineStr"><is><t xml:space="preserve">' +
            escapeXml(text) + '</t></is></c>';
        }
      }
      data += '</row>';
    });
    data += '</sheetData>';

    var freeze = headerRows > 0
      ? '<sheetViews><sheetView workbookViewId="0" tabSelected="1">' +
        '<pane ySplit="' + headerRows + '" topLeftCell="A' + (headerRows + 1) +
        '" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>'
      : '<sheetViews><sheetView workbookViewId="0" tabSelected="1"/></sheetViews>';

    var filter = headerRows > 0 && rows.length > 1
      ? '<autoFilter ref="A1:' + columnName(maxCols - 1) + rows.length + '"/>' : '';

    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<dimension ref="A1:' + lastRef + '"/>' +
      freeze +
      '<sheetFormatPr defaultRowHeight="16.5"/>' +
      cols + data + filter +
      '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>' +
      '</worksheet>';
  }

  function writeXlsx(rows, options) {
    var opts = options || {};
    var sheetName = opts.sheetName || 'Sheet1';
    var workbook = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheets><sheet name="' + escapeXml(sheetName.slice(0, 31)) + '" sheetId="1" r:id="rId1"/></sheets>' +
      '</workbook>';

    var entries = [
      { name: '[Content_Types].xml', data: Zip.utf8Encode(CONTENT_TYPES) },
      { name: '_rels/.rels', data: Zip.utf8Encode(ROOT_RELS) },
      { name: 'xl/workbook.xml', data: Zip.utf8Encode(workbook) },
      { name: 'xl/_rels/workbook.xml.rels', data: Zip.utf8Encode(WORKBOOK_RELS) },
      { name: 'xl/styles.xml', data: Zip.utf8Encode(STYLES_XML) },
      { name: 'xl/worksheets/sheet1.xml', data: Zip.utf8Encode(sheetXml(rows, opts)) }
    ];
    return Zip.zip(entries);
  }

  var api = {
    readXlsx: readXlsx,
    writeXlsx: writeXlsx,
    fillVerticalMerges: fillVerticalMerges,
    columnIndex: columnIndex,
    columnName: columnName,
    unescapeXml: unescapeXml,
    escapeXml: escapeXml
  };

  global.XlsxUtil = api;
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
})(typeof globalThis !== 'undefined' ? globalThis : this);
