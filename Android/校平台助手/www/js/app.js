/*!
 * app.js —— 校平台助手 · 移动版交互层
 * 纯原生 JS，无框架、无网络请求。
 */
(function () {
  'use strict';

  var STORAGE_KEY = 'xptApp.v1';
  var MATRIX_KEY = 'xptMatrix.v1';
  var $ = function (selector, root) { return (root || document).querySelector(selector); };
  var $$ = function (selector, root) { return Array.prototype.slice.call((root || document).querySelectorAll(selector)); };
  var tick = function () { return new Promise(function (resolve) { setTimeout(resolve, 16); }); };

  var state = {
    tab: 'import',
    grade: '高一',
    sourceName: '',
    items: [],
    matrix: null,
    merges: [],
    filter: 'all',
    settings: { withLabels: true },
    installPrompt: null
  };

  var generated = { docs: [], names: [], grade: '高一' };
  var saveTimer = null;
  var toastTimer = null;
  var busyDepth = 0;

  /* ----------------------------- 工具函数 ----------------------------- */
  function escapeHtml(text) {
    return String(text == null ? '' : text)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

  function pad2(n) { return (n < 10 ? '0' : '') + n; }
  function stamp() {
    var d = new Date();
    return d.getFullYear() + pad2(d.getMonth() + 1) + pad2(d.getDate());
  }

  function toast(message) {
    var el = $('#toast');
    el.textContent = message;
    el.classList.add('show');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(function () { el.classList.remove('show'); }, 2800);
  }

  function busy(show, text) {
    var el = $('#busy');
    if (show) {
      busyDepth++;
      $('#busy-text').textContent = text || '处理中…';
      el.hidden = false;
    } else {
      busyDepth = Math.max(0, busyDepth - 1);
      if (!busyDepth) el.hidden = true;
    }
  }

  function isStandalone() {
    return window.matchMedia('(display-mode: standalone)').matches ||
      window.navigator.standalone === true;
  }

  /* ----------------------------- 本地存储 ----------------------------- */
  function saveNow() {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify({
        grade: state.grade,
        sourceName: state.sourceName,
        counted: state.counted || 0,
        items: state.items.map(function (item) {
          return {
            time: item.time, project: item.project, activity: item.activity,
            year: item.year, hours: item.hours, content: item.content || ''
          };
        }),
        settings: state.settings,
        savedAt: Date.now()
      }));
    } catch (error) { /* 隐私模式或空间不足时静默失败 */ }
  }

  function scheduleSave() {
    clearTimeout(saveTimer);
    saveTimer = setTimeout(saveNow, 350);
  }

  function saveMatrix() {
    try {
      if (state.matrix) {
        sessionStorage.setItem(MATRIX_KEY, JSON.stringify({
          matrix: state.matrix, merges: state.merges, sourceName: state.sourceName
        }));
      } else {
        sessionStorage.removeItem(MATRIX_KEY);
      }
    } catch (error) { /* 超出会话存储时仅本次可用 */ }
  }

  function loadState() {
    try {
      var raw = localStorage.getItem(STORAGE_KEY);
      if (!raw) return;
      var data = JSON.parse(raw);
      if (data && Array.isArray(data.items)) {
        state.items = data.items;
        state.grade = data.grade || '高一';
        state.sourceName = data.sourceName || '';
        state.counted = data.counted || 0;
        if (data.settings) state.settings = Object.assign(state.settings, data.settings);
      }
    } catch (error) { /* 忽略损坏的缓存 */ }
    try {
      var rawMatrix = sessionStorage.getItem(MATRIX_KEY);
      if (rawMatrix) {
        var parsed = JSON.parse(rawMatrix);
        if (parsed && Array.isArray(parsed.matrix)) {
          state.matrix = parsed.matrix;
          state.merges = parsed.merges || [];
          state.sourceName = parsed.sourceName || state.sourceName;
        }
      }
    } catch (error) { /* 忽略 */ }
  }

  /* ----------------------------- 导航 ----------------------------- */
  var TAB_NAMES = { import: '导入', fill: '填写', stats: '统计', me: '我的' };

  function switchTab(tab, options) {
    var opts = options || {};
    if (!TAB_NAMES[tab]) return;
    state.tab = tab;
    $$('.view').forEach(function (view) {
      var active = view.getAttribute('data-view') === tab;
      view.hidden = !active;
      view.classList.toggle('is-active', active);
    });
    $$('.tab').forEach(function (button) {
      button.classList.toggle('is-active', button.getAttribute('data-tab') === tab);
    });
    if (opts.push !== false) {
      try {
        history.pushState({ tab: tab }, '', '#' + tab);
      } catch (error) { /* file:// 下部分浏览器不支持 */ }
    }
    window.scrollTo({ top: 0, behavior: 'auto' });
    if (tab === 'fill') {
      updateFillProgress();
      autosizeTextareas();
    }
  }

  /* ----------------------------- 渲染：首页 ----------------------------- */
  function renderGrade() {
    $$('#grade-seg .seg-btn').forEach(function (button) {
      button.classList.toggle('is-active', button.getAttribute('data-grade') === state.grade);
    });
  }

  function timeRange(items) {
    var values = [];
    items.forEach(function (item) {
      var match = /(\d{4})[.\-\/年](\d{1,2})[.\-\/月](\d{1,2})/.exec(item.time || '');
      if (match) {
        values.push({ key: Number(match[1] + pad2(match[2]) + pad2(match[3])), text: Number(match[2]) + '.' + Number(match[3]) });
      }
    });
    if (!values.length) return '—';
    values.sort(function (a, b) { return a.key - b.key; });
    var first = values[0].text;
    var last = values[values.length - 1].text;
    return first === last ? first : first + '–' + last;
  }

  function renderSummary() {
    var card = $('#summary-card');
    var hasItems = state.items.length > 0;
    card.hidden = !hasItems;
    $('#fill-total').textContent = state.items.length;
    if (!hasItems) {
      $('#sum-file').textContent = '—';
      return;
    }
    $('#sum-file').textContent = state.sourceName || '校平台数据';
    var categories = {};
    state.items.forEach(function (item) { categories[item.project || '其他'] = true; });
    $('#sum-count').textContent = state.items.length;
    $('#sum-exact').textContent = state.counted || 0;
    $('#sum-cats').textContent = Object.keys(categories).length;
    $('#sum-days').textContent = timeRange(state.items);
    $('#sum-sub').textContent = '已解析 · ' + state.grade + ' · ' + state.items.length + ' 条活动';
  }

  /* ----------------------------- 渲染：填写 ----------------------------- */
  function contentLength(item) { return (item.content || '').trim().length; }
  function isDone(item) { return contentLength(item) > 0; }

  function renderFill() {
    var list = $('#fill-list');
    var empty = $('#fill-empty');
    var actions = $('#fill-actions');
    var hasItems = state.items.length > 0;
    empty.hidden = hasItems;
    actions.hidden = !hasItems;
    list.hidden = !hasItems;
    if (!hasItems) {
      list.innerHTML = '';
      return;
    }

    var html = '';
    state.items.forEach(function (item, index) {
      var len = contentLength(item);
      var done = len > 0;
      var hidden = state.filter === 'todo' && done || state.filter === 'done' && !done;
      html += '<article class="fill-item' + (done ? ' is-done' : '') + '" data-index="' + index + '"' + (hidden ? ' hidden' : '') + '>' +
        '<div class="fi-top">' +
          '<span class="fi-index">' + (index + 1) + '</span>' +
          '<div class="fi-chips">' +
            (item.time ? '<span class="fi-chip time">' + escapeHtml(item.time) + '</span>' : '') +
            (item.project ? '<span class="fi-chip">' + escapeHtml(item.project) + '</span>' : '') +
          '</div>' +
          '<button class="fi-copy" type="button" data-act="copy" data-index="' + index + '" aria-label="复制这条活动的提示语">' +
            '<svg class="icon"><use href="#i-copy"></use></svg>' +
          '</button>' +
        '</div>' +
        '<h3 class="fi-title">' + escapeHtml(item.activity || item.project || '未命名活动') + '</h3>' +
        '<p class="fi-meta">' + (item.year ? escapeHtml(item.year) : '') + '</p>' +
        '<textarea class="fi-textarea" data-index="' + index + '" rows="3" ' +
          'placeholder="写下这次活动的感悟，或粘贴 AI 生成的内容…">' + escapeHtml(item.content || '') + '</textarea>' +
        '<div class="fi-foot">' +
          '<span class="fi-done-badge"><svg class="icon"><use href="#i-check"></use></svg> 已填写</span>' +
          '<span class="fi-count' + (len >= 180 ? ' done' : '') + '">' + len + ' 字</span>' +
        '</div>' +
      '</article>';
    });
    list.innerHTML = html;
    autosizeTextareas();
    updateFillProgress();
  }

  function autosizeTextareas() {
    $$('#fill-list textarea').forEach(function (area) {
      area.style.height = 'auto';
      var height = area.scrollHeight;
      if (!height) return;
      area.style.height = Math.min(Math.max(height, 92), 320) + 'px';
    });
  }

  function updateFillProgress() {
    var total = state.items.length;
    var done = 0;
    state.items.forEach(function (item) { if (isDone(item)) done++; });
    var percent = total ? Math.round(done / total * 100) : 0;
    $('#fill-count').textContent = done;
    $('#fill-total').textContent = total;
    $('#fill-percent').textContent = percent + '%';
    $('#fill-bar').style.width = percent + '%';
    $('#btn-generate-text').textContent = total
      ? '生成 Word 文档' + (done ? '（' + done + '/' + total + '）' : '')
      : '生成 Word 文档';
    var dot = $('#tab-dot');
    dot.hidden = !total || done >= total;
    $$('#fill-filter .chip[data-filter]').forEach(function (chip) {
      var filter = chip.getAttribute('data-filter');
      chip.classList.toggle('is-active', filter === state.filter);
    });
  }

  function updateItemUI(index) {
    var card = $('#fill-list .fill-item[data-index="' + index + '"]');
    if (!card) return;
    var item = state.items[index];
    var len = contentLength(item);
    var done = len > 0;
    card.classList.toggle('is-done', done);
    var count = $('.fi-count', card);
    if (count) {
      count.textContent = len + ' 字';
      count.classList.toggle('done', len >= 180);
    }
    if (state.filter === 'todo' && done) card.hidden = true;
    if (state.filter === 'done' && !done) card.hidden = true;
    updateFillProgress();
  }

  function applyFilter(filter) {
    state.filter = filter;
    $$('#fill-list .fill-item').forEach(function (card) {
      var index = Number(card.getAttribute('data-index'));
      var done = isDone(state.items[index]);
      card.hidden = (filter === 'todo' && done) || (filter === 'done' && !done);
    });
    updateFillProgress();
  }

  /* ----------------------------- 渲染：统计 ----------------------------- */
  function renderStats() {
    var empty = $('#stats-empty');
    var hasItems = state.items.length > 0;
    empty.hidden = hasItems;
    $('#stat-total').textContent = hasItems ? DataUtil.formatHours(DataUtil.computeStats(state.items).total) : '0';
    $('#stats-sub').textContent = hasItems
      ? state.grade + ' · ' + state.items.length + ' 条活动 · 仅供参考'
      : '导入 Excel 后自动统计';

    var stats = DataUtil.computeStats(state.items);
    var max = 0;
    stats.rows.forEach(function (row) { max = Math.max(max, row.hours); });
    var html = '';
    stats.rows.forEach(function (row) {
      var width = max > 0 ? Math.max(3, Math.round(row.hours / max * 100)) : 0;
      html += '<div class="stat-row' + (row.hours ? '' : ' is-empty') + '">' +
        '<div class="stat-top"><span class="stat-label">' + escapeHtml(row.label) + '</span>' +
        '<span class="stat-hours' + (row.hours ? '' : ' zero') + '">' +
        (row.hours ? DataUtil.formatHours(row.hours) + ' 小时' : '本次无填写') + '</span></div>' +
        '<div class="stat-track"><i class="stat-fill" style="width:' + width + '%"></i></div>' +
        '</div>';
    });
    $('#stat-list').innerHTML = html || '<p class="muted tiny">暂无数据</p>';
    $('#stat-count-label').textContent = hasItems ? '共 ' + state.items.length + ' 条' : '—';
  }

  /* ----------------------------- 渲染：我的 ----------------------------- */
  function renderMe() {
    var on = state.settings.withLabels !== false;
    $('#format-switch').classList.toggle('on', on);
    $('#format-label').textContent = on
      ? '带标题标签（时间 / 项目 / 主题 / 感悟）'
      : '纯内容（仅主题 + 感悟正文）';
    var installCard = $('#install-card');
    installCard.hidden = isStandalone();
  }

  function renderAll() {
    renderGrade();
    renderSummary();
    renderFill();
    renderStats();
    renderMe();
  }

  /* ----------------------------- 文件读取 ----------------------------- */
  function readFileBuffer(file) {
    if (file.arrayBuffer) return file.arrayBuffer();
    return new Promise(function (resolve, reject) {
      var reader = new FileReader();
      reader.onload = function () { resolve(reader.result); };
      reader.onerror = function () { reject(reader.error || new Error('文件读取失败')); };
      reader.readAsArrayBuffer(file);
    });
  }

  function readFileText(file) {
    if (file.text) return file.text();
    return new Promise(function (resolve, reject) {
      var reader = new FileReader();
      reader.onload = function () { resolve(reader.result); };
      reader.onerror = function () { reject(reader.error || new Error('文件读取失败')); };
      reader.readAsText(file, 'utf-8');
    });
  }

  function itemKey(item) { return (item.time || '') + '|' + (item.activity || ''); }

  function applyParsed(result, matrix, merges, fileName) {
    var previous = {};
    state.items.forEach(function (item) { previous[itemKey(item)] = item.content || ''; });

    state.items = result.items.map(function (item) {
      var key = itemKey(item);
      if (previous[key]) item.content = previous[key];
      return item;
    });
    state.counted = result.exactCount;
    state.sourceName = fileName;
    state.matrix = matrix;
    state.merges = merges;
    state.filter = 'all';
    saveMatrix();
    saveNow();
    renderAll();
    switchTab('import');
    setTimeout(function () {
      var card = $('#summary-card');
      if (!card || card.hidden) return;
      try { card.scrollIntoView({ behavior: 'smooth', block: 'start' }); }
      catch (error) { card.scrollIntoView(); }
    }, 320);
  }

  function importFile(file) {
    if (!file) return;
    var name = file.name || '未命名文件';
    if (/\.xls$/i.test(name)) {
      toast('不支持旧版 .xls，请用 Excel/WPS 另存为 .xlsx 后再导入。');
      return;
    }
    if (!/\.(xlsx|csv)$/i.test(name)) {
      toast('请选择 .xlsx 或 .csv 文件。');
      return;
    }
    busy(true, '正在解析文件…');
    tick().then(function () {
      var lower = name.toLowerCase();
      var promise = lower.endsWith('.csv')
        ? readFileText(file).then(function (text) {
          return { matrix: DataUtil.parseCsv(text), merges: [] };
        })
        : readFileBuffer(file).then(function (buffer) {
          return XlsxUtil.readXlsx(buffer);
        });
      return promise.then(function (parsed) {
        var result = DataUtil.processMatrix(parsed.matrix, parsed.merges || [], state.grade);
        if (!result.items.length) {
          throw new Error('「' + state.grade + '」没有匹配到活动。请切换年级，或确认文件是校平台导出的综合素质评价 Excel。');
        }
        applyParsed(result, parsed.matrix, parsed.merges || [], name);
        toast('已识别 ' + result.items.length + ' 条活动，需填写 ' + result.exactCount + ' 个校平台');
      });
    }).catch(function (error) {
      toast(error && error.message ? error.message : '解析失败，请检查文件格式。');
    }).then(function () {
      busy(false);
    });
  }

  /* ----------------------------- 复制 / 下载 ----------------------------- */
  function copyText(text) {
    return new Promise(function (resolve) {
      if (navigator.clipboard && navigator.clipboard.writeText) {
        navigator.clipboard.writeText(text).then(function () { resolve(true); }, function () { resolve(fallbackCopy(text)); });
      } else {
        resolve(fallbackCopy(text));
      }
    });
  }

  function fallbackCopy(text) {
    var area = document.createElement('textarea');
    area.value = text;
    area.setAttribute('readonly', '');
    area.style.position = 'fixed';
    area.style.top = '-1000px';
    area.style.opacity = '0';
    document.body.appendChild(area);
    area.select();
    area.setSelectionRange(0, text.length);
    var ok = false;
    try { ok = document.execCommand('copy'); } catch (error) { ok = false; }
    area.remove();
    return ok;
  }

  function base64FromBytes(bytes) {
    var binary = '';
    var chunk = 0x8000;
    for (var i = 0; i < bytes.length; i += chunk) {
      binary += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
    }
    return btoa(binary);
  }

  function downloadBlob(blob, filename) {
    var bridge = window.AndroidSaver;
    if (bridge && typeof bridge.saveBase64 === 'function') {
      var reader = new FileReader();
      reader.onload = function () {
        try {
          var result = String(reader.result);
          var base64 = result.slice(result.indexOf(',') + 1);
          bridge.saveBase64(filename, blob.type || 'application/octet-stream', base64);
          toast('已保存：' + filename);
        } catch (error) {
          toast('保存失败，请改用浏览器打开后下载。');
        }
      };
      reader.readAsDataURL(blob);
      return;
    }
    var url = URL.createObjectURL(blob);
    var link = document.createElement('a');
    link.href = url;
    link.download = filename;
    link.rel = 'noopener';
    link.style.display = 'none';
    document.body.appendChild(link);
    link.click();
    setTimeout(function () {
      link.remove();
      URL.revokeObjectURL(url);
    }, 1500);
  }

  function canShareFiles() {
    return !!(navigator.canShare && navigator.share);
  }

  function shareFiles(files, title) {
    if (!canShareFiles()) return Promise.resolve(false);
    var payload = { files: files, title: title || '校平台材料' };
    if (!navigator.canShare(payload)) return Promise.resolve(false);
    return navigator.share(payload).then(function () {
      return true;
    }, function (error) {
      return error && error.name === 'AbortError';
    });
  }

  /* ----------------------------- 弹层 ----------------------------- */
  function openSheet(title, bodyHtml, actions, onClose) {
    var sheet = $('#sheet');
    $('#sheet-title').textContent = title;
    $('#sheet-body').innerHTML = bodyHtml;
    var foot = $('#sheet-foot');
    foot.innerHTML = '';
    (actions || []).forEach(function (action) {
      var button = document.createElement('button');
      button.type = 'button';
      button.className = 'btn ' + (action.primary ? 'btn-primary' : 'btn-soft');
      button.textContent = action.label;
      button.addEventListener('click', function () {
        if (action.onClick) action.onClick();
        else closeSheet();
      });
      foot.appendChild(button);
    });
    foot.hidden = !(actions && actions.length);
    sheet.hidden = false;
    document.body.style.overflow = 'hidden';
    sheet._onClose = onClose || null;
  }

  function closeSheet() {
    var sheet = $('#sheet');
    if (sheet.hidden) return;
    sheet.hidden = true;
    document.body.style.overflow = '';
    if (sheet._onClose) { var fn = sheet._onClose; sheet._onClose = null; fn(); }
  }

  function confirmSheet(title, message, confirmLabel, onConfirm, options) {
    var opts = options || {};
    openSheet(title, '<p class="sheet-text">' + escapeHtml(message) + '</p>', [
      { label: opts.cancelLabel || '取消', onClick: closeSheet },
      { label: confirmLabel, primary: true, onClick: function () { closeSheet(); onConfirm(); } }
    ]);
  }

  /* ----------------------------- 业务动作 ----------------------------- */
  function copyAllPrompt() {
    if (!state.items.length) { toast('请先导入 Excel 文件'); return; }
    copyText(DataUtil.buildPrompt(state.items)).then(function (ok) {
      toast(ok ? '提示语已复制，可粘贴到 DeepSeek 等 AI 工具' : '复制失败，请长按选择文本复制');
    });
  }

  function exportMaterials() {
    if (!state.items.length) { toast('请先导入 Excel 文件'); return; }
    try {
      busy(true, '正在生成材料表…');
      var rows = DataUtil.materialsRows(state.items);
      var bytes = XlsxUtil.writeXlsx(rows, {
        sheetName: '需要的材料',
        headerRows: 1,
        colWidths: [6, 14, 26, 42, 24, 60]
      });
      var filename = '需要的材料_' + state.grade + '_' + stamp() + '.xlsx';
      downloadBlob(new Blob([bytes], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      }), filename);
      toast('已导出材料表，可在 Excel/WPS 中继续填写');
    } catch (error) {
      toast('导出失败：' + (error.message || error));
    } finally {
      busy(false);
    }
  }

  function generateDocuments(scope) {
    if (!state.items.length) { toast('请先导入 Excel 文件'); return; }
    var withLabels = state.settings.withLabels !== false;
    var targets = [];
    state.items.forEach(function (item, index) {
      if (scope === 'filled' && !isDone(item)) return;
      targets.push(index);
    });
    if (!targets.length) { toast('还没有填写任何感悟'); return; }

    closeSheet();
    busy(true, '正在生成 ' + targets.length + ' 个 Word 文档…');
    tick().then(function () {
      var names = DataUtil.documentNames(state.items);
      var files = [];
      var docs = [];
      for (var i = 0; i < targets.length; i++) {
        var index = targets[i];
        var item = state.items[index];
        var bytes = DocxUtil.evaluationDocx(item, { withLabels: withLabels });
        files.push({ name: names[index], data: bytes });
        docs.push({ name: names[index], bytes: bytes, index: index });
      }
      var archive = ZipUtil.zip(files);
      var zipName = '感悟文档_' + state.grade + '_' + stamp() + '.zip';
      generated = { docs: docs, names: names, grade: state.grade, archive: archive, zipName: zipName };

      var missing = targets.filter(function (index) { return !isDone(state.items[index]); }).length;
      var body = '<p class="sheet-text">已生成 <b>' + docs.length + '</b> 个 Word 文档。' +
        (scope === 'filled'
          ? '<br>本次只包含已填写感悟的活动。'
          : (missing ? '<br>其中 ' + missing + ' 条未填写感悟，已按空内容生成。' : '')) +
        '<br>已开始下载压缩包，如未自动下载，请点下方按钮。</p>' +
        '<div class="doc-list">' + docs.slice(0, 40).map(function (doc, idx) {
          return '<div class="doc-row"><span class="doc-ico"><svg class="icon"><use href="#i-file"></use></svg></span>' +
            '<span class="doc-name">' + escapeHtml(doc.name) + '</span>' +
            '<button class="doc-dl" type="button" data-doc="' + idx + '">下载</button></div>';
        }).join('') + '</div>' +
        (docs.length > 40 ? '<p class="muted tiny" style="margin-top:10px">仅列出前 40 个，其余请下载压缩包。</p>' : '');

      openSheet('生成完成', body, [
        { label: '分享', onClick: function () { shareDocuments(); } },
        {
          label: '下载全部（.zip）', primary: true, onClick: function () {
            downloadBlob(new Blob([archive], { type: 'application/zip' }), zipName);
            toast('已开始下载压缩包');
          }
        }
      ]);

      downloadBlob(new Blob([archive], { type: 'application/zip' }), zipName);
    }).catch(function (error) {
      toast('生成失败：' + (error && error.message ? error.message : error));
    }).then(function () {
      busy(false);
    });
  }

  function shareDocuments() {
    if (!generated.docs.length) { toast('请先生成文档'); return; }
    var files = generated.docs.map(function (doc) {
      return new File([doc.bytes], doc.name, {
        type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
      });
    });
    shareFiles(files, '校平台感悟文档').then(function (ok) {
      if (!ok) toast('当前环境不支持分享，请下载压缩包');
    });
  }

  function chooseGenerate() {
    if (!state.items.length) { toast('请先导入 Excel 文件'); return; }
    var total = state.items.length;
    var done = 0;
    state.items.forEach(function (item) { if (isDone(item)) done++; });
    if (!done) {
      confirmSheet('还没有填写感悟', '你还没有填写任何感悟，生成的 Word 会没有正文内容。仍要生成吗？', '继续生成', function () {
        generateDocuments('all');
      });
      return;
    }
    if (done < total) {
      openSheet('生成 Word 文档',
        '<p class="sheet-text">共 <b>' + total + '</b> 条活动，已填写 <b>' + done + '</b> 条。' +
        '<br>未填写的 ' + (total - done) + ' 条会生成空感悟文档，建议只生成已填写的部分。</p>',
        [
          { label: '取消', onClick: closeSheet },
          { label: '全部生成', onClick: function () { generateDocuments('all'); } },
          { label: '仅已填写', primary: true, onClick: function () { generateDocuments('filled'); } }
        ]);
      return;
    }
    generateDocuments('all');
  }

  function previewItems() {
    if (!state.items.length) { toast('请先导入 Excel 文件'); return; }
    var rows = state.items.map(function (item, index) {
      return '<tr><td>' + (index + 1) + '</td>' +
        '<td class="time">' + escapeHtml(item.time) + '</td>' +
        '<td>' + escapeHtml(item.project) + '</td>' +
        '<td class="title">' + escapeHtml(item.activity) + '</td>' +
        '<td>' + (isDone(item) ? '已填' : '待填') + '</td></tr>';
    }).join('');
    openSheet('材料清单（' + state.items.length + ' 条）',
      '<div class="preview-wrap"><table class="preview-table">' +
      '<colgroup><col style="width:8%"><col style="width:21%"><col style="width:20%">' +
      '<col style="width:38%"><col style="width:13%"></colgroup>' +
      '<thead><tr><th>#</th><th>时间</th><th>项目</th><th>主题</th><th>状态</th></tr></thead>' +
      '<tbody>' + rows + '</tbody></table></div>',
      [{ label: '关闭', primary: true, onClick: closeSheet }]);
  }

  function openHelp() {
    openSheet('使用说明', HELP_HTML, [{ label: '知道了', primary: true, onClick: closeSheet }]);
  }

  function openPrivacy() {
    openSheet('隐私与免责声明', PRIVACY_HTML, [{ label: '我知道了', primary: true, onClick: closeSheet }]);
  }

  function installApp() {
    if (state.installPrompt) {
      state.installPrompt.prompt();
      state.installPrompt.userChoice.then(function () {
        state.installPrompt = null;
      });
      return;
    }
    openSheet('安装到手机',
      '<div class="sheet-text">' +
      '<h3>安卓（Chrome / Edge / 华为浏览器）</h3>' +
      '<p>点右上角「⋮」菜单 →「添加到主屏幕」或「安装应用」，之后就能从桌面直接打开，断网也能用。</p>' +
      '<h3>iPhone / iPad（Safari）</h3>' +
      '<p>点底部「分享」按钮 →「添加到主屏幕」。</p>' +
      '<h3>微信内打开</h3>' +
      '<p>微信内置浏览器不支持安装，请点右上角「…」→「在浏览器打开」后再添加。</p>' +
      '<h3>想要 .apk 安装包？</h3>' +
      '<p>本应用是离线网页应用，可用 Android Studio 的 WebView 壳打包（详见随附文档），或使用 HBuilderX 云打包。</p>' +
      '</div>',
      [{ label: '知道了', primary: true, onClick: closeSheet }]);
  }

  function clearData() {
    confirmSheet('清除本机数据', '将删除已导入的活动列表和所有感悟草稿，且无法恢复。建议先在「我的 → 导出材料表」备份。', '确认清除', function () {
      state.items = [];
      state.matrix = null;
      state.merges = [];
      state.sourceName = '';
      state.counted = 0;
      state.filter = 'all';
      try {
        localStorage.removeItem(STORAGE_KEY);
        sessionStorage.removeItem(MATRIX_KEY);
      } catch (error) { /* 忽略 */ }
      renderAll();
      switchTab('import');
      toast('已清除本机数据');
    });
  }

  function switchGrade(grade) {
    if (grade === state.grade) return;
    if (state.items.length && !state.matrix) {
      toast('切换年级需要重新导入原 Excel（当前草稿不会丢失）');
      return;
    }
    var previousGrade = state.grade;
    state.grade = grade;
    renderGrade();
    scheduleSave();
    if (!state.matrix) {
      renderSummary();
      return;
    }
    try {
      var result = DataUtil.processMatrix(state.matrix, state.merges, grade);
      if (!result.items.length) {
        state.grade = previousGrade;
        renderGrade();
        toast('「' + grade + '」没有匹配到活动');
        return;
      }
      applyParsed(result, state.matrix, state.merges, state.sourceName);
      toast('已切换为' + grade + '，共 ' + result.items.length + ' 条活动');
    } catch (error) {
      state.grade = previousGrade;
      renderGrade();
      toast(error.message || '切换失败');
    }
  }

  /* ----------------------------- 事件绑定 ----------------------------- */
  function bindEvents() {
    $('#tabbar').addEventListener('click', function (event) {
      var tab = event.target.closest('.tab');
      if (!tab) return;
      switchTab(tab.getAttribute('data-tab'));
    });

    $('#grade-seg').addEventListener('click', function (event) {
      var button = event.target.closest('.seg-btn');
      if (button) switchGrade(button.getAttribute('data-grade'));
    });

    $('#btn-pick').addEventListener('click', function () { $('#file-input').click(); });
    $('#file-input').addEventListener('change', function (event) {
      var file = event.target.files && event.target.files[0];
      event.target.value = '';
      importFile(file);
    });

    $('#btn-start-fill').addEventListener('click', function () { switchTab('fill'); });
    $('#btn-copy-all').addEventListener('click', copyAllPrompt);
    $('#btn-export').addEventListener('click', exportMaterials);
    $('#btn-preview').addEventListener('click', previewItems);
    $('#btn-generate').addEventListener('click', chooseGenerate);
    $('#btn-copy-all-fill').addEventListener('click', copyAllPrompt);
    $('#btn-help').addEventListener('click', openHelp);
    $('#btn-open-help').addEventListener('click', openHelp);
    $('#btn-open-privacy').addEventListener('click', openPrivacy);
    $('#btn-install').addEventListener('click', installApp);
    $('#btn-clear').addEventListener('click', clearData);
    $('#btn-backup').addEventListener('click', exportMaterials);

    $('#btn-format').addEventListener('click', function () {
      state.settings.withLabels = state.settings.withLabels === false;
      renderMe();
      scheduleSave();
      toast(state.settings.withLabels ? 'Word 将带标题标签' : 'Word 只输出主题与正文');
    });

    $$('[data-goto]').forEach(function (button) {
      button.addEventListener('click', function () {
        switchTab(button.getAttribute('data-goto'));
      });
    });

    $('#fill-filter').addEventListener('click', function (event) {
      var chip = event.target.closest('.chip[data-filter]');
      if (chip) applyFilter(chip.getAttribute('data-filter'));
    });

    var list = $('#fill-list');
    list.addEventListener('input', function (event) {
      var area = event.target.closest('textarea[data-index]');
      if (!area) return;
      var index = Number(area.getAttribute('data-index'));
      if (!state.items[index]) return;
      state.items[index].content = area.value;
      area.style.height = 'auto';
      area.style.height = Math.min(Math.max(area.scrollHeight, 92), 320) + 'px';
      updateItemUI(index);
      scheduleSave();
    });

    list.addEventListener('click', function (event) {
      var button = event.target.closest('[data-act="copy"]');
      if (!button) return;
      var index = Number(button.getAttribute('data-index'));
      var item = state.items[index];
      if (!item) return;
      copyText(DataUtil.itemPrompt(item)).then(function (ok) {
        toast(ok ? '已复制第 ' + (index + 1) + ' 条提示语' : '复制失败，请长按选择文本');
      });
    });

    $('#sheet-close').addEventListener('click', closeSheet);
    $('#sheet-backdrop').addEventListener('click', closeSheet);

    $('#sheet-body').addEventListener('click', function (event) {
      var button = event.target.closest('[data-doc]');
      if (!button) return;
      var doc = generated.docs[Number(button.getAttribute('data-doc'))];
      if (!doc) return;
      downloadBlob(new Blob([doc.bytes], {
        type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
      }), doc.name);
    });

    document.addEventListener('keydown', function (event) {
      if (event.key === 'Escape') closeSheet();
    });

    window.addEventListener('popstate', function (event) {
      var tab = event.state && event.state.tab;
      switchTab(tab && TAB_NAMES[tab] ? tab : 'import', { push: false });
    });

    window.addEventListener('beforeinstallprompt', function (event) {
      event.preventDefault();
      state.installPrompt = event;
      renderMe();
    });

    window.addEventListener('appinstalled', function () {
      state.installPrompt = null;
      renderMe();
      toast('已安装到主屏幕');
    });

    // 桌面端拖拽导入
    var uploadCard = $('#upload-card');
    ['dragenter', 'dragover'].forEach(function (name) {
      uploadCard.addEventListener(name, function (event) {
        event.preventDefault();
        uploadCard.classList.add('dragover');
      });
    });
    ['dragleave', 'drop'].forEach(function (name) {
      uploadCard.addEventListener(name, function (event) {
        event.preventDefault();
        uploadCard.classList.remove('dragover');
      });
    });
    uploadCard.addEventListener('drop', function (event) {
      var file = event.dataTransfer && event.dataTransfer.files && event.dataTransfer.files[0];
      importFile(file);
    });

    document.addEventListener('visibilitychange', function () {
      if (document.hidden) saveNow();
    });
    window.addEventListener('pagehide', saveNow);
  }

  /* ----------------------------- 静态文案 ----------------------------- */
  var HELP_HTML = [
    '<div class="sheet-text">',
    '<h3>三步流程</h3>',
    '<p><b>① 导入：</b>在校平台导出综合素质评价 Excel（.xlsx），在「导入」页选择年级后选中文件。</p>',
    '<p><b>② 填写：</b>「填写」页会按年级筛出需要你填的活动；逐条写感悟，或复制提示语到 DeepSeek 生成后粘贴回来。内容自动保存。</p>',
    '<p><b>③ 生成：</b>点「生成 Word 文档」，每条活动生成一份 .docx，可打包下载或分享。</p>',
    '<h3>文件要求</h3>',
    '<ul>',
    '<li>必须是校平台导出的 .xlsx（旧版 .xls 请先另存为 .xlsx），也支持 .csv。</li>',
    '<li>表头需包含「活动起止」「活动项目」「活动课程名称」「填写年段」。</li>',
    '<li>有合并单元格也没关系，会自动拆开并按年段筛选。</li>',
    '</ul>',
    '<h3>年级与筛选规则</h3>',
    '<p>按「填写年段」列筛选：高一包含高一 / 高一、高二 / 所有学生 / 三个年段 / 主题班会等；高二、高三同理。与桌面版 V2.0 的规则一致。</p>',
    '<h3>换手机 / 备份</h3>',
    '<p>在「我的 → 导出材料表」得到 xlsx；换机后在新设备导入这个文件即可继续填写（已填内容会一起带过去）。</p>',
    '<h3>常见问题</h3>',
    '<p><b>识别不到表头：</b>确认是校平台导出的原始文件，而不是自己改过表头的表格。</p>',
    '<p><b>生成后找不到文件：</b>安卓一般保存在「下载」目录；也可在生成完成后点「分享」直接发到微信/QQ。</p>',
    '<p><b>无法下载：</b>请用 Chrome、Edge、Safari 等浏览器打开；微信内置浏览器请先「在浏览器打开」。</p>',
    '<p><b>数据在哪：</b>只保存在本机浏览器存储中，不上传服务器。清除浏览器数据或本应用数据会丢失草稿。</p>',
    '<h3>联系开发者</h3>',
    '<p>邮箱：gyqx-33@qq.com</p>',
    '</div>'
  ].join('');

  var PRIVACY_HTML = [
    '<div class="sheet-text">',
    '<h3>一、软件性质</h3>',
    '<p>本应用为免费、非商业性的辅助工具，按“原样”提供，不对准确性或适用性作任何保证。开发者保留随时更新或停止维护的权利。</p>',
    '<h3>二、数据与隐私</h3>',
    '<p>所有 Excel 解析、Word 生成均在你的手机本地完成，<b>不联网、不上传、不收集任何学生信息</b>。数据仅保存在本机浏览器存储中，卸载应用或清除数据即删除。</p>',
    '<p>你应确保所处理的数据来源合法，并遵守学校规定及《个人信息保护法》等法律法规。</p>',
    '<h3>三、使用风险</h3>',
    '<p>使用本应用的全部风险由你自行承担。请在操作前自行备份原始 Excel 与已生成文档；因误操作、设备故障等造成的数据丢失，开发者不承担责任。</p>',
    '<h3>四、禁止事项</h3>',
    '<p>严禁将本应用用于商业牟利、二次分发，或用于伪造、篡改综合素质评价等违规用途。严禁导出违反法律法规的内容。</p>',
    '<h3>五、其他</h3>',
    '<p>继续使用即视为你已阅读并同意本声明。最终解释权归开发者所有。联系方式：gyqx-33@qq.com。</p>',
    '<p style="margin-top:14px">版本：移动版 v3.0 · 开发者：By-Sinc_33</p>',
    '</div>'
  ].join('');

  /* ----------------------------- 启动 ----------------------------- */
  function init() {
    loadState();
    bindEvents();
    renderAll();
    var initial = String(location.hash || '').replace(/^#/, '');
    switchTab(TAB_NAMES[initial] ? initial : 'import', { push: false });
    try {
      history.replaceState({ tab: state.tab }, '', '#' + state.tab);
    } catch (error) { /* 忽略 file:// 限制 */ }

    if ('serviceWorker' in navigator && /^https?:$/.test(location.protocol)) {
      window.addEventListener('load', function () {
        navigator.serviceWorker.register('sw.js').catch(function () { /* 离线缓存失败不影响使用 */ });
      });
    }
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init);
  } else {
    init();
  }
})();
