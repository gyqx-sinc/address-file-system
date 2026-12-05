/* CDP 端到端测试 + 截图：真实导入样例 Excel → 填写 → 生成 Word → 四个页面截图 */
'use strict';

const fs = require('fs');
const path = require('path');
const { spawn } = require('child_process');

const ROOT = path.resolve(__dirname, '..');
const EDGE = 'C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe';
const PORT = 9333;
const BASE = 'http://127.0.0.1:8765/index.html';
const PROFILE = path.join(process.env.TEMP || '.', 'xpt-cdp-profile');
const SHOTS = path.join(__dirname, 'shots');
const DOWNLOADS = path.join(__dirname, 'downloads');
const WWW = path.join(ROOT, 'www');
const WWW_FIXTURES = path.join(WWW, 'fixtures');

const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

class CDP {
  constructor(url) {
    this.ws = new WebSocket(url);
    this.id = 0;
    this.pending = new Map();
    this.consoleErrors = [];
    this.exceptions = [];
  }
  async open() {
    await new Promise((resolve, reject) => {
      this.ws.addEventListener('open', resolve, { once: true });
      this.ws.addEventListener('error', reject, { once: true });
    });
    this.ws.addEventListener('message', (event) => {
      const msg = JSON.parse(event.data);
      if (msg.id && this.pending.has(msg.id)) {
        const { resolve, reject } = this.pending.get(msg.id);
        this.pending.delete(msg.id);
        if (msg.error) reject(new Error(msg.error.message + ' ' + (msg.error.data || '')));
        else resolve(msg.result);
        return;
      }
      if (msg.method === 'Runtime.consoleAPICalled' && msg.params.type === 'error') {
        this.consoleErrors.push(msg.params.args.map((a) => a.value || a.description || '').join(' '));
      }
      if (msg.method === 'Runtime.exceptionThrown') {
        const detail = msg.params.exceptionDetails;
        this.exceptions.push((detail.exception && detail.exception.description) || detail.text);
      }
    });
  }
  send(method, params) {
    const id = ++this.id;
    return new Promise((resolve, reject) => {
      this.pending.set(id, { resolve, reject });
      this.ws.send(JSON.stringify({ id, method, params: params || {} }));
    });
  }
  close() { try { this.ws.close(); } catch (error) { /* ignore */ } }
}

async function waitFor(fn, timeout, label) {
  const started = Date.now();
  for (;;) {
    const value = await fn();
    if (value) return value;
    if (Date.now() - started > timeout) throw new Error('等待超时：' + label);
    await sleep(120);
  }
}

async function main() {
  fs.mkdirSync(SHOTS, { recursive: true });
  fs.rmSync(DOWNLOADS, { recursive: true, force: true });
  fs.mkdirSync(DOWNLOADS, { recursive: true });
  fs.rmSync(PROFILE, { recursive: true, force: true });

  // 供页面 fetch 的样例文件（测试结束后删除）
  fs.mkdirSync(WWW_FIXTURES, { recursive: true });
  fs.copyFileSync(path.join(__dirname, 'fixtures', 'sample-sept.xlsx'), path.join(WWW_FIXTURES, 'sample.xlsx'));

  const edge = spawn(EDGE, [
    '--headless=new', '--no-sandbox', '--disable-gpu', '--no-first-run',
    '--no-default-browser-check', '--disable-extensions', '--hide-scrollbars',
    '--remote-debugging-port=' + PORT, '--user-data-dir=' + PROFILE,
    '--window-size=390,844', 'about:blank'
  ], { stdio: 'ignore' });

  let cdp;
  try {
    const version = await waitFor(async () => {
      try {
        const res = await fetch('http://127.0.0.1:' + PORT + '/json/version');
        return await res.json();
      } catch (error) { return null; }
    }, 15000, 'DevTools 端口');

    const newTarget = await fetch('http://127.0.0.1:' + PORT + '/json/new?about:blank', { method: 'PUT' }).then((r) => r.json());
    cdp = new CDP(newTarget.webSocketDebuggerUrl);
    await cdp.open();

    await cdp.send('Page.enable');
    await cdp.send('Runtime.enable');
    await cdp.send('Emulation.setDeviceMetricsOverride', {
      width: 390, height: 844, deviceScaleFactor: 2, mobile: true,
      screenWidth: 390, screenHeight: 844
    });
    await cdp.send('Emulation.setTouchEmulationEnabled', { enabled: true, maxTouchPoints: 5 });
    await cdp.send('Page.setDownloadBehavior', { behavior: 'allow', downloadPath: DOWNLOADS }).catch(() => {});

    const evaluate = async (expression, awaitPromise) => {
      const result = await cdp.send('Runtime.evaluate', {
        expression, awaitPromise: !!awaitPromise, returnByValue: true, userGesture: true
      });
      if (result.exceptionDetails) {
        throw new Error('JS 异常：' + JSON.stringify(result.exceptionDetails.exception &&
          result.exceptionDetails.exception.description || result.exceptionDetails.text));
      }
      return result.result.value;
    };

    const shot = async (name) => {
      await sleep(320);
      const result = await cdp.send('Page.captureScreenshot', {
        format: 'png', captureBeyondViewport: false, fromSurface: true
      });
      fs.writeFileSync(path.join(SHOTS, name), Buffer.from(result.data, 'base64'));
      console.log('  shot ' + name);
    };

    const metrics = {};
    const report = {};

    // 初次导航
    await cdp.send('Page.navigate', { url: BASE });
    await waitFor(() => evaluate("document.readyState === 'complete' && !!document.querySelector('#btn-pick')"),
      15000, '首页加载');
    await sleep(400);
    // 清空本地数据后整页重新加载，确保初始状态干净
    await evaluate('localStorage.clear(); sessionStorage.clear(); true');
    await cdp.send('Page.navigate', { url: BASE + '?fresh=1' });
    await waitFor(() => evaluate("document.readyState === 'complete' && !!document.querySelector('#btn-pick')"),
      15000, '首页重载');
    await sleep(500);

    metrics.emptySummary = await evaluate("document.querySelector('#summary-card').hidden");
    await shot('3-01-import-empty.png');

    // 真实导入
    console.log('  导入 sample.xlsx …');
    await evaluate(`(async () => {
      const response = await fetch('fixtures/sample.xlsx');
      const buffer = await response.arrayBuffer();
      const file = new File([buffer], '9月份 校平台填写.xlsx',
        { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const transfer = new DataTransfer();
      transfer.items.add(file);
      const input = document.querySelector('#file-input');
      input.files = transfer.files;
      input.dispatchEvent(new Event('change', { bubbles: true }));
      return true;
    })()`, true);

    await waitFor(() => evaluate("!document.querySelector('#summary-card').hidden"), 20000, '解析结果');
    await sleep(500);
    metrics.import = await evaluate(`({
      count: document.querySelector('#sum-count').textContent,
      exact: document.querySelector('#sum-exact').textContent,
      cats: document.querySelector('#sum-cats').textContent,
      days: document.querySelector('#sum-days').textContent,
      file: document.querySelector('#sum-file').textContent,
      total: document.querySelector('#fill-total').textContent
    })`);
    await shot('3-02-import-summary.png');

    // 查看清单
    await evaluate("document.querySelector('#btn-preview').click(); true");
    await waitFor(() => evaluate("!document.querySelector('#sheet').hidden"), 5000, '清单弹层');
    await shot('3-03-preview.png');
    await evaluate("document.querySelector('#sheet-close').click(); true");
    await sleep(300);

    // 进入填写
    await evaluate("document.querySelector('#btn-start-fill').click(); true");
    await sleep(500);
    await shot('3-04-fill.png');

    // 填写前 3 条
    await evaluate(`(() => {
      const samples = [
        '通过这次空军招飞宣传，我第一次认真思考了未来的职业方向。招飞不仅要求过硬的身体素质，更需要坚定的意志和家国情怀。我意识到生涯规划不是空想，而是要把兴趣、能力与国家需要结合起来，从当下的每一次锻炼和学习做起。',
        '这次班会让我明白，校园欺凌不只是肢体冲突，冷嘲热讽和孤立同样会伤人。作为班级一员，我不能做沉默的旁观者，遇到这样的情况要及时告诉老师，也要主动关心被孤立的同学，让班级真正成为温暖的地方。',
        '考后的一段时间我确实有些焦虑，这次班会教我用合理归因的方式看待成绩：把注意力放在可改进的学习方法上，而不是一味否定自己。今后我会用运动和倾诉调节情绪，把每一次考试都当作一次诊断。'
      ];
      document.querySelectorAll('.fi-textarea').forEach((area, index) => {
        if (index >= samples.length) return;
        area.value = samples[index];
        area.dispatchEvent(new Event('input', { bubbles: true }));
      });
      return true;
    })()`);
    await sleep(600);
    metrics.fill = await evaluate(`({
      done: document.querySelector('#fill-count').textContent,
      percent: document.querySelector('#fill-percent').textContent,
      cardCount: document.querySelectorAll('.fill-item').length,
      firstDone: document.querySelector('.fill-item').classList.contains('is-done')
    })`);
    await shot('3-05-fill-partial.png');

    // 生成（未填完 → 选项弹层）
    await evaluate('window.scrollTo(0, 0); document.querySelector("#btn-generate").click(); true');
    await waitFor(() => evaluate("!document.querySelector('#sheet').hidden"), 5000, '生成选项');
    await shot('3-06-generate-options.png');
    await evaluate(`(() => {
      const buttons = Array.from(document.querySelectorAll('#sheet-foot button'));
      const target = buttons.find((b) => b.textContent.includes('仅已填写'));
      (target || buttons[buttons.length - 1]).click();
      return true;
    })()`);
    await waitFor(() => evaluate("document.querySelector('#sheet-title').textContent === '生成完成'"), 20000, '生成完成');
    await sleep(900);
    metrics.generated = await evaluate(`({
      rows: document.querySelectorAll('.doc-row').length,
      title: document.querySelector('#sheet-title').textContent
    })`);
    await shot('3-07-result.png');
    await evaluate("document.querySelector('#sheet-close').click(); true");
    await sleep(300);

    // 统计
    await evaluate(`document.querySelector('[data-tab="stats"]').click(); true`);
    await sleep(500);
    metrics.stats = await evaluate(`({
      total: document.querySelector('#stat-total').textContent,
      rows: document.querySelectorAll('.stat-row').length,
      first: (document.querySelector('.stat-hours') || {}).textContent
    })`);
    await shot('3-08-stats.png');

    // 我的
    await evaluate(`document.querySelector('[data-tab="me"]').click(); true`);
    await sleep(400);
    await shot('3-09-me.png');

    // 使用说明
    await evaluate("document.querySelector('#btn-open-help').click(); true");
    await waitFor(() => evaluate("!document.querySelector('#sheet').hidden"), 5000, '说明弹层');
    await shot('3-10-help.png');
    await evaluate("document.querySelector('#sheet-close').click(); true");

    // 深色模式
    await cdp.send('Emulation.setEmulatedMedia', { features: [{ name: 'prefers-color-scheme', value: 'dark' }] });
    await evaluate(`document.querySelector('[data-tab="import"]').click(); true`);
    await sleep(500);
    await shot('3-11-dark.png');
    await cdp.send('Emulation.setEmulatedMedia', { features: [] });

    // 单文件版冒烟测试（file:// 直接打开）
    const singleFile = path.join(ROOT, 'dist', '校平台助手-单文件版.html').replace(/\\/g, '/');
    await cdp.send('Page.navigate', { url: encodeURI('file:///' + singleFile) });
    await waitFor(() => evaluate("document.readyState === 'complete' && !!document.querySelector('#btn-pick')"),
      15000, '单文件版加载');
    await sleep(500);
    metrics.singleFile = await evaluate(`({
      title: document.title,
      pick: !!document.querySelector('#btn-pick'),
      zip: typeof ZipUtil !== 'undefined',
      xlsx: typeof XlsxUtil !== 'undefined',
      docx: typeof DocxUtil !== 'undefined',
      data: typeof DataUtil !== 'undefined',
      app: typeof DataUtil !== 'undefined' && !!document.querySelector('#tabbar')
    })`);
    await evaluate(`document.querySelector('[data-tab="me"]').click(); true`);
    await sleep(300);
    metrics.singleFile.meVisible = await evaluate(`!document.querySelector('[data-view="me"]').hidden`);

    // 下载结果
    const downloads = fs.readdirSync(DOWNLOADS);
    metrics.downloads = downloads;
    metrics.consoleErrors = cdp.consoleErrors;
    metrics.exceptions = cdp.exceptions;
    report.metrics = metrics;
    fs.writeFileSync(path.join(SHOTS, 'report.json'), JSON.stringify(report, null, 2), 'utf8');

    console.log('\n导入：' + JSON.stringify(metrics.import));
    console.log('填写：' + JSON.stringify(metrics.fill));
    console.log('生成：' + JSON.stringify(metrics.generated));
    console.log('统计：' + JSON.stringify(metrics.stats));
    console.log('下载：' + JSON.stringify(downloads));
    console.log('单文件：' + JSON.stringify(metrics.singleFile));
    console.log('控制台错误：' + JSON.stringify(metrics.consoleErrors));
    console.log('未捕获异常：' + JSON.stringify(metrics.exceptions));

    const failures = [];
    if (metrics.emptySummary !== true) failures.push('空状态仍显示汇总卡片');
    if (metrics.import.count !== '16') failures.push('导入条数异常：' + metrics.import.count);
    if (metrics.import.exact !== '5') failures.push('校平台数异常：' + metrics.import.exact);
    if (metrics.fill.done !== '3') failures.push('填写计数异常：' + metrics.fill.done);
    if (metrics.generated.rows !== 3) failures.push('生成文档数异常：' + metrics.generated.rows);
    if (!downloads.some((name) => name.endsWith('.zip'))) failures.push('未产生 zip 下载');
    if (!metrics.singleFile.pick || !metrics.singleFile.zip || !metrics.singleFile.xlsx ||
        !metrics.singleFile.docx || !metrics.singleFile.data) failures.push('单文件版脚本未正常加载');
    if (metrics.singleFile.meVisible !== true) failures.push('单文件版导航异常');
    if (metrics.consoleErrors.length) failures.push('存在控制台错误');
    if (metrics.exceptions.length) failures.push('存在未捕获异常');
    if (failures.length) {
      console.log('\n失败：\n- ' + failures.join('\n- '));
      process.exitCode = 1;
    } else {
      console.log('\nE2E 全部通过');
    }
  } finally {
    if (cdp) cdp.close();
    edge.kill();
    fs.rmSync(WWW_FIXTURES, { recursive: true, force: true });
  }
}

main().catch((error) => {
  console.error('E2E 失败：', error);
  process.exit(1);
});
