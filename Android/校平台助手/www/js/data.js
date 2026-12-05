/*!
 * data.js —— 校平台数据处理规则（与桌面版 V2.0 保持一致）
 * 表头识别 / 年级筛选 / 劳动项目改名 / 课时统计 / 文案生成 / 文件命名
 */
(function (global) {
  'use strict';

  var HEADERS = ['序号', '活动起止', '维度', '活动项目', '承担角色', '活动课程名称',
    '填写年段', '活动地点', '次数', '活动课时/小时'];

  // 兼容本 App 导出的“需要的材料.xlsx”再次导入（activities / content 列）
  var ALIASES = { 'activities': '活动课程名称', '活动课程': '活动课程名称', 'content': 'content' };

  var GRADES = {
    '高一': {
      label: '高一',
      pattern: '高一|高一、高二|高一、高三|所有学生|所有团员学生|三个年段|主题班会|学生提供自己做家务照片|如有参加志愿者服务活动，可以填写|如有参加中草药种植基地劳动，可以填写|照片班主任自行提供',
      exact: ['高一', '高一、高二', '三个年段',
        '所有学生（本月有值周的班级填写，未轮到的班级等后续再补充）（一学期填写一次）',
        '所有学生（学生自行提供家务劳动照片，3月份已经填写的，不用再填写）（一学期填写一次）',
        '所有学生', '所有团员学生', '主题班会根据各班开展的情况填写', '学生提供自己做家务照片',
        '照片班主任自行提供', '如有参加志愿者服务活动，可以填写',
        '如有参加中草药种植基地劳动，可以填写']
    },
    '高二': {
      label: '高二',
      pattern: '高二|高一、高二|所有学生|所有团员学生|三个年段|主题班会|学生提供自己做家务照片|如有参加志愿者服务活动，可以填写|如有参加中草药种植基地劳动，可以填写|照片班主任自行提供',
      exact: ['高二', '高一、高二', '三个年段',
        '所有学生（本月有值周的班级填写，未轮到的班级等后续再补充）（一学期填写一次）',
        '所有学生（学生自行提供家务劳动照片，3月份已经填写的，不用再填写）（一学期填写一次）',
        '照片班主任自行提供', '所有学生', '所有团员学生', '主题班会根据各班开展的情况填写',
        '学生提供自己做家务照片', '如有参加志愿者服务活动，可以填写',
        '如有参加中草药种植基地劳动，可以填写']
    },
    '高三': {
      label: '高三',
      pattern: '高三|所有学生|所有团员学生|三个年段|主题班会|学生提供自己做家务照片|如有参加志愿者服务活动，可以填写|如有参加中草药种植基地劳动，可以填写|照片班主任自行提供',
      exact: ['高三', '三个年段',
        '所有学生（本月有值周的班级填写，未轮到的班级等后续再补充）（一学期填写一次）',
        '所有学生（学生自行提供家务劳动照片，3月份已经填写的，不用再填写）（一学期填写一次）',
        '所有学生', '所有团员学生', '主题班会根据各班开展的情况填写', '学生提供自己做家务照片',
        '照片班主任自行提供', '如有参加志愿者服务活动，可以填写',
        '如有参加中草药种植基地劳动，可以填写']
    }
  };

  var LABOR_MAP = {
    '实践项目：日常生活劳动': '日常生活劳动',
    '实践项目：服务性劳动': '服务性劳动',
    '实践项目：生产劳动': '生产劳动'
  };

  var STAT_KEYS = [
    ['主题班会', '主题班会'],
    ['集体活动', '集体活动'],
    ['实践项目：日常生活劳动', '日常生活劳动'],
    ['爱党爱国教育', '爱党爱国教育'],
    ['党团活动', '党团活动'],
    ['实践项目：服务性劳动', '服务性劳动'],
    ['实践项目：生产劳动', '生产劳动']
  ];

  function normalizeHeader(text) {
    return String(text == null ? '' : text).replace(/[\s\u3000]+/g, '').trim();
  }

  function normalizeText(text) {
    return String(text == null ? '' : text).replace(/\r\n?/g, '\n').trim();
  }

  function toNumber(text) {
    if (typeof text === 'number') return isFinite(text) ? text : 0;
    var raw = String(text == null ? '' : text).trim();
    if (!raw) return 0;
    // 与桌面版保持一致：只接受纯数字（"每次1" 这类描述不猜测其数值）
    if (!/^[+-]?(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?$/.test(raw)) return 0;
    var value = parseFloat(raw);
    return isFinite(value) ? value : 0;
  }

  function findHeader(matrix) {
    var known = HEADERS.map(normalizeHeader);
    var best = null;
    var limit = Math.min(matrix.length, 25);
    for (var r = 0; r < limit; r++) {
      var row = matrix[r] || [];
      var hits = 0;
      var seen = {};
      for (var c = 0; c < row.length; c++) {
        var name = normalizeHeader(row[c]);
        if (known.indexOf(name) >= 0 && !seen[name]) {
          seen[name] = true;
          hits++;
        }
      }
      if (hits >= 4 && (!best || hits > best.hits)) best = { row: r, hits: hits };
    }
    return best ? best.row : -1;
  }

  function buildColumnMap(matrix, headerRow) {
    var map = {};
    var known = HEADERS.map(normalizeHeader);
    var width = 0;
    for (var r = 0; r <= headerRow; r++) width = Math.max(width, (matrix[r] || []).length);
    for (var c = 0; c < width; c++) {
      var name = '';
      for (var rr = headerRow; rr >= Math.max(0, headerRow - 2); rr--) {
        var candidate = normalizeHeader((matrix[rr] || [])[c]);
        if (!candidate) continue;
        if (ALIASES[candidate]) candidate = ALIASES[candidate];
        if (known.indexOf(candidate) >= 0 || candidate === 'content') { name = candidate; break; }
        if (!name) name = candidate;
      }
      if (name && !map[name]) map[name] = c;
    }
    return map;
  }

  function cell(row, map, name) {
    var index = map[name];
    if (index == null || !row) return '';
    var value = row[index];
    return value == null ? '' : String(value);
  }

  /**
   * 解析表格矩阵
   * @param {string[][]} matrix
   * @param {Array<{r1:number,c1:number,r2:number,c2:number}>} merges
   * @param {string} grade 高一/高二/高三
   */
  function processMatrix(matrix, merges, grade) {
    var rules = GRADES[grade];
    if (!rules) throw new Error('未知年级：' + grade);

    var filled = matrix;
    if (global.XlsxUtil && merges && merges.length) {
      filled = global.XlsxUtil.fillVerticalMerges(
        matrix.map(function (row) { return row.slice(); }), merges
      );
    }

    var headerRow = findHeader(filled);
    if (headerRow < 0) {
      throw new Error('没有识别到校平台表头（需要包含“活动项目”“活动课程名称”“填写年段”等列），请确认导出文件是否正确。');
    }
    var map = buildColumnMap(filled, headerRow);
    var missing = ['活动起止', '活动项目', '活动课程名称', '填写年段'].filter(function (name) {
      return map[name] == null;
    });
    if (missing.length) {
      throw new Error('缺少必要列：' + missing.join('、') + '。请重新从校平台导出标准 Excel。');
    }

    var pattern = new RegExp(rules.pattern);
    var exact = {};
    rules.exact.forEach(function (value) { exact[value] = true; });

    var items = [];
    var exactCount = 0;
    var skippedByYear = 0;
    var emptyRows = 0;

    for (var r = headerRow + 1; r < filled.length; r++) {
      var row = filled[r] || [];
      var project = normalizeText(cell(row, map, '活动项目'));
      var activity = normalizeText(cell(row, map, '活动课程名称'));
      var time = normalizeText(cell(row, map, '活动起止'));
      var year = normalizeText(cell(row, map, '填写年段'));
      var content = map.content != null ? normalizeText(cell(row, map, 'content')) : '';

      if (!project && !activity) { emptyRows++; continue; }
      if (project === '活动项目' || activity === '活动课程名称') continue;
      if (time.indexOf('注意') >= 0) continue;
      if (LABOR_MAP[project]) activity = LABOR_MAP[project];

      // 已经是本 App 导出的材料表（填写年段被标记为 TRUE），视为已按年级筛选过
      var prefiltered = /^(true|TRUE|1)$/.test(year);
      if (!prefiltered && !pattern.test(year)) { skippedByYear++; continue; }
      if (exact[year]) exactCount++;

      items.push({
        index: r + 1,
        time: time,
        project: project,
        activity: activity,
        year: year,
        hours: toNumber(cell(row, map, '活动课时/小时')),
        content: content
      });
    }

    return {
      grade: grade,
      headerRow: headerRow,
      items: items,
      exactCount: exactCount,
      skippedByYear: skippedByYear,
      emptyRows: emptyRows,
      columns: Object.keys(map)
    };
  }

  function computeStats(items) {
    var list = STAT_KEYS.map(function (pair) {
      var keyword = pair[0];
      var label = pair[1];
      var hours = 0;
      var count = 0;
      items.forEach(function (item) {
        if (String(item.project).indexOf(keyword) >= 0) {
          hours += toNumber(item.hours);
          count++;
        }
      });
      return { label: label, keyword: keyword, hours: Math.round(hours * 100) / 100, count: count };
    });
    var total = list.reduce(function (sum, row) { return sum + row.hours; }, 0);
    return { rows: list, total: Math.round(total * 100) / 100 };
  }

  function buildPrompt(items, style) {
    var lines = items.map(function (item, index) {
      var title = item.activity || item.project || '活动';
      return (index + 1) + '. ' + title + '（' + (item.time || '时间未填') + '，' + (item.project || '项目未填') + '）';
    });
    if (style === 'short') {
      return '请分别生成关于[' + items.map(function (item) {
        return item.activity || item.project;
      }).map(function (text) { return '"' + String(text).replace(/\n/g, ' ') + '"'; }).join(',') +
        ']的感悟200字';
    }
    return '请为下面每一项高中综合素质评价活动，各写一段约 200 字的感悟。\n' +
      '要求：结合活动内容与个人真实体验，语言真诚、具体，不写空话套话；每段独立成段，不要加标题。\n\n' +
      lines.join('\n');
  }

  function itemPrompt(item) {
    return '请以高中生第一人称，写一段约 200 字的综合素质评价感悟。\n' +
      '活动主题：' + (item.activity || '未填写') + '\n' +
      '活动项目：' + (item.project || '未填写') + '\n' +
      '活动时间：' + (item.time || '未填写') + '\n' +
      '要求：结合活动过程与真实感受，语言自然真诚，不写空话套话。';
  }

  function materialsRows(items) {
    var rows = [['序号', '活动起止', '活动项目', 'activities', '填写年段', 'content']];
    items.forEach(function (item, index) {
      rows.push([
        index + 1,
        item.time,
        item.project,
        item.activity,
        item.year,
        item.content || ''
      ]);
    });
    return rows;
  }

  var ILLEGAL_FILENAME = /[\\/:*?"<>|\u0000-\u001f]/g;

  function safeFilename(name, fallback) {
    var text = String(name == null ? '' : name)
      .replace(/\r?\n/g, ' ')
      .replace(ILLEGAL_FILENAME, '_')
      .replace(/\s+/g, ' ')
      .replace(/^\.+/, '')
      .trim();
    if (!text) text = fallback || '未命名';
    if (text.length > 60) text = text.slice(0, 60).trim();
    return text;
  }

  /** 为每条记录生成互不重复的 Word 文件名 */
  function documentNames(items) {
    var used = {};
    return items.map(function (item, index) {
      var base = safeFilename((item.time || '') + (item.activity || ''), '感悟' + (index + 1));
      var name = base;
      var suffix = 2;
      while (used[name]) {
        name = base + '(' + suffix + ')';
        suffix++;
      }
      used[name] = true;
      return name + '.docx';
    });
  }

  function formatHours(value) {
    var number = Math.round((toNumber(value)) * 100) / 100;
    return Number.isInteger(number) ? String(number) : String(number);
  }

  /* ------------------------------ CSV ------------------------------ */
  function parseCsv(text) {
    var content = String(text || '').replace(/^\uFEFF/, '');
    var delimiter = ',';
    var firstLine = content.split(/\r?\n/)[0] || '';
    if (firstLine.indexOf('\t') >= 0 && firstLine.indexOf(',') < 0) delimiter = '\t';
    var rows = [];
    var row = [];
    var field = '';
    var quoted = false;
    for (var i = 0; i < content.length; i++) {
      var ch = content[i];
      if (quoted) {
        if (ch === '"') {
          if (content[i + 1] === '"') { field += '"'; i++; }
          else quoted = false;
        } else field += ch;
      } else if (ch === '"') {
        quoted = true;
      } else if (ch === delimiter) {
        row.push(field); field = '';
      } else if (ch === '\n') {
        row.push(field); rows.push(row); row = []; field = '';
      } else if (ch === '\r') {
        /* skip */
      } else {
        field += ch;
      }
    }
    if (field.length || row.length) { row.push(field); rows.push(row); }
    return rows.filter(function (line) {
      return line.some(function (value) { return String(value).trim() !== ''; });
    });
  }

  var api = {
    HEADERS: HEADERS,
    GRADES: GRADES,
    processMatrix: processMatrix,
    computeStats: computeStats,
    buildPrompt: buildPrompt,
    itemPrompt: itemPrompt,
    materialsRows: materialsRows,
    documentNames: documentNames,
    safeFilename: safeFilename,
    formatHours: formatHours,
    toNumber: toNumber,
    parseCsv: parseCsv,
    findHeader: findHeader
  };

  global.DataUtil = api;
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
})(typeof globalThis !== 'undefined' ? globalThis : this);
