/*!
 * docx.js —— 零依赖 .docx 生成
 * 生成与桌面版「材料.docx」一致的四行式感悟文档：
 *   时间：… / 项目：… / 主题：… / 感悟：…
 * 也可输出纯内容（不带标签）版本。
 */
(function (global) {
  'use strict';

  var Zip = (typeof ZipUtil !== 'undefined') ? ZipUtil
    : (typeof require === 'function' ? require('./zip.js') : null);

  function escapeXml(text) {
    return String(text == null ? '' : text)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  var CONTENT_TYPES = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
    '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
    '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>' +
    '</Types>';

  var ROOT_RELS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
    '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>' +
    '</Relationships>';

  var DOCUMENT_RELS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
    '</Relationships>';

  var STYLES_XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    '<w:docDefaults>' +
    '<w:rPrDefault><w:rPr><w:rFonts w:ascii="宋体" w:eastAsia="宋体" w:hAnsi="宋体" w:cs="宋体"/>' +
    '<w:sz w:val="24"/><w:szCs w:val="24"/><w:lang w:val="en-US" w:eastAsia="zh-CN"/></w:rPr></w:rPrDefault>' +
    '<w:pPrDefault><w:pPr><w:spacing w:line="360" w:lineRule="auto"/></w:pPr></w:pPrDefault>' +
    '</w:docDefaults>' +
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' +
    '</w:styles>';

  function runXml(text, options) {
    var opts = options || {};
    var rPr = '<w:rPr><w:rFonts w:ascii="宋体" w:eastAsia="宋体" w:hAnsi="宋体" w:cs="宋体"/>' +
      (opts.bold ? '<w:b/><w:bCs/>' : '') +
      (opts.size ? '<w:sz w:val="' + opts.size + '"/><w:szCs w:val="' + opts.size + '"/>' : '') +
      '</w:rPr>';
    var pieces = String(text == null ? '' : text).split('\n');
    var body = '';
    for (var i = 0; i < pieces.length; i++) {
      if (i > 0) body += '<w:br/>';
      body += '<w:t xml:space="preserve">' + escapeXml(pieces[i]) + '</w:t>';
    }
    if (!body) body = '<w:t xml:space="preserve"></w:t>';
    return '<w:r>' + rPr + body + '</w:r>';
  }

  function paragraphXml(paragraph) {
    var p = typeof paragraph === 'string' ? { text: paragraph } : paragraph;
    var pPr = '<w:pPr>';
    if (p.align) pPr += '<w:jc w:val="' + p.align + '"/>';
    if (p.indentChars) {
      pPr += '<w:ind w:firstLineChars="' + Math.round(p.indentChars * 100) +
        '" w:firstLine="' + Math.round(p.indentChars * 240) + '"/>';
    }
    pPr += '<w:spacing w:before="' + (p.before == null ? 0 : p.before) +
      '" w:after="' + (p.after == null ? 0 : p.after) +
      '" w:line="' + (p.line || 360) + '" w:lineRule="auto"/>' +
      (p.keepNext ? '<w:keepNext/>' : '') + '</w:pPr>';
    var runs = '';
    var content = p.runs || [{ text: p.text, bold: p.bold, size: p.size }];
    content.forEach(function (run) { runs += runXml(run.text, run); });
    return '<w:p>' + pPr + runs + '</w:p>';
  }

  function documentXml(paragraphs) {
    var body = paragraphs.map(paragraphXml).join('');
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<w:body>' + body +
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>' +
      '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" ' +
      'w:header="851" w:footer="992" w:gutter="0"/></w:sectPr>' +
      '</w:body></w:document>';
  }

  function coreXml(options) {
    var opts = options || {};
    var now = new Date().toISOString().replace(/\.\d{3}Z$/, 'Z');
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ' +
      'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" ' +
      'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
      '<dc:title>' + escapeXml(opts.title || '综合素质评价') + '</dc:title>' +
      '<dc:creator>' + escapeXml(opts.creator || '校平台助手') + '</dc:creator>' +
      '<cp:lastModifiedBy>' + escapeXml(opts.creator || '校平台助手') + '</cp:lastModifiedBy>' +
      '<dcterms:created xsi:type="dcterms:W3CDTF">' + now + '</dcterms:created>' +
      '<dcterms:modified xsi:type="dcterms:W3CDTF">' + now + '</dcterms:modified>' +
      '</cp:coreProperties>';
  }

  var APP_XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" ' +
    'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
    '<Application>校平台助手</Application><DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop>' +
    '<Company></Company><LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc>' +
    '<HyperlinksChanged>false</HyperlinksChanged><AppVersion>16.0000</AppVersion></Properties>';

  function buildDocx(paragraphs, options) {
    var opts = options || {};
    var entries = [
      { name: '[Content_Types].xml', data: Zip.utf8Encode(CONTENT_TYPES) },
      { name: '_rels/.rels', data: Zip.utf8Encode(ROOT_RELS) },
      { name: 'word/document.xml', data: Zip.utf8Encode(documentXml(paragraphs)) },
      { name: 'word/_rels/document.xml.rels', data: Zip.utf8Encode(DOCUMENT_RELS) },
      { name: 'word/styles.xml', data: Zip.utf8Encode(STYLES_XML) },
      { name: 'docProps/core.xml', data: Zip.utf8Encode(coreXml(opts)) },
      { name: 'docProps/app.xml', data: Zip.utf8Encode(APP_XML) }
    ];
    return Zip.zip(entries);
  }

  function cleanText(text) {
    return String(text == null ? '' : text).replace(/\r\n/g, '\n').replace(/\r/g, '\n').trim();
  }

  /**
   * 生成单条感悟文档
   * @param {{time:string, project:string, activity:string, content:string}} item
   * @param {{withLabels?:boolean}} [options]
   */
  function evaluationDocx(item, options) {
    var opts = options || {};
    var withLabels = opts.withLabels !== false;
    var content = cleanText(item.content);
    var paragraphs = withLabels
      ? [
        '时间：' + cleanText(item.time),
        '项目：' + cleanText(item.project),
        '主题：' + cleanText(item.activity),
        { text: '感悟：' + content, align: 'both', indentChars: 2 },
        { text: '', line: 700 }
      ]
      : [
        { text: cleanText(item.activity), bold: true, align: 'center', size: 28, after: 240 },
        { text: content, align: 'both', indentChars: 2 }
      ];
    return buildDocx(paragraphs, { title: cleanText(item.activity) + ' 感悟' });
  }

  var api = {
    buildDocx: buildDocx,
    evaluationDocx: evaluationDocx,
    documentXml: documentXml,
    escapeXml: escapeXml
  };
  global.DocxUtil = api;
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
})(typeof globalThis !== 'undefined' ? globalThis : this);
