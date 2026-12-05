/* 在 Android WebView 中通过 CDP 做端到端验证：导入真实 Excel、填写、生成 Word、保存到下载目录 */
'use strict';

const fs = require('fs');
const path = require('path');

const BASE_DIR = path.resolve(__dirname, '..');
const FIXTURE = path.join(__dirname, 'fixtures', 'sample-sept.xlsx');
const PORT = Number(process.env.CDP_PORT || 9222);
const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

class CDP {
  constructor(url) {
    this.ws = new WebSocket(url);
    this.id = 0;
    this.pending = new Map();
    this.errors = [];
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
        if (msg.error) reject(new Error(JSON.stringify(msg.error)));
        else resolve(msg.result);
        return;
      }
      if (msg.method === 'Runtime.exceptionThrown') {
        const detail = msg.params.exceptionDetails;
        this.errors.push((detail.exception && detail.exception.description) || detail.text);
      }
      if (msg.method === 'Runtime.consoleAPICalled' && msg.params.type === 'error') {
        this.errors.push(msg.params.args.map((arg) => arg.value || arg.description || '').join(' '));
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
  const start = Date.now();
  for (;;) {
    const value = await fn();
    if (value) return value;
    if (Date.now() - start > timeout) throw new Error('等待超时：' + label);
    await sleep(150);
  }
}

(async () => {
  const targets = await fetch('http://127.0.0.1:' + PORT + '/json/list').then((res) => res.json());
  const target = targets.find((item) => item.url && item.url.includes('appassets.local')) || targets[0];
  if (!target) throw new Error('没有找到 WebView 调试目标');
  console.log('target:', target.title, target.url);

  const cdp = new CDP(target.webSocketDebuggerUrl);
  await cdp.open();
  await cdp.send('Runtime.enable');
  await cdp.send('Page.enable');

  const evaluate = async (expression, awaitPromise) => {
    const result = await cdp.send('Runtime.evaluate', {
      expression, awaitPromise: !!awaitPromise, returnByValue: true, userGesture: true
    });
    if (result.exceptionDetails) {
      throw new Error('JS 异常：' + JSON.stringify(result.exceptionDetails));
    }
    return result.result.value;
  };

  await waitFor(() => evaluate("document.readyState === 'complete' && !!document.querySelector('#btn-pick')"),
    20000, '页面加载');
  console.log('页面已加载');

  const before = await evaluate(`({
    title: document.title,
    bridge: typeof window.AndroidSaver,
    items: document.querySelectorAll('.fill-item').length
  })`);
  console.log('初始状态:', JSON.stringify(before));

  const base64 = fs.readFileSync(FIXTURE).toString('base64');
  console.log('样例文件 base64 长度:', base64.length);

  await evaluate(`(async () => {
    const bin = atob(${JSON.stringify(base64)});
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    const file = new File([bytes], '9月份 校平台填写.xlsx',
      { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const transfer = new DataTransfer();
    transfer.items.add(file);
    const input = document.querySelector('#file-input');
    input.files = transfer.files;
    input.dispatchEvent(new Event('change', { bubbles: true }));
    return true;
  })()`, true);

  await waitFor(() => evaluate("!document.querySelector('#summary-card').hidden"), 30000, '解析完成');
  await sleep(500);
  const imported = await evaluate(`({
    count: document.querySelector('#sum-count').textContent,
    exact: document.querySelector('#sum-exact').textContent,
    days: document.querySelector('#sum-days').textContent,
    items: document.querySelectorAll('.fill-item').length,
    toast: document.querySelector('#toast').textContent
  })`);
  console.log('导入结果:', JSON.stringify(imported));

  await evaluate(`document.querySelector('#btn-start-fill').click(); true`);
  await sleep(600);

  await evaluate(`(() => {
    const texts = [
      '通过这次活动，我更加理解了坚持与责任的意义。作为高中生，我要把课堂上学到的道理落实到日常行动中，主动承担班级事务，关心身边的同学，在点滴中提升自己。',
      '这次主题班会让我意识到，成长不仅是成绩的提升，更是心态和习惯的改变。今后我会合理安排时间，遇到困难及时向老师和同学请教，用更积极的态度面对学习与生活。',
      '参与活动的过程也是一次自我反思。我学会了换位思考，体会到集体协作的重要性，也发现了自己在表达和行动上的不足，接下来会有针对性地改进。'
    ];
    document.querySelectorAll('.fi-textarea').forEach((area, index) => {
      if (index >= texts.length) return;
      area.value = texts[index];
      area.dispatchEvent(new Event('input', { bubbles: true }));
    });
    return true;
  })()`);
  await sleep(700);
  const filled = await evaluate(`({
    done: document.querySelector('#fill-count').textContent,
    total: document.querySelector('#fill-total').textContent,
    percent: document.querySelector('#fill-percent').textContent
  })`);
  console.log('填写结果:', JSON.stringify(filled));

  await evaluate(`window.scrollTo(0, 0); document.querySelector('#btn-generate').click(); true`);
  await waitFor(() => evaluate("!document.querySelector('#sheet').hidden"), 10000, '生成弹层');
  await sleep(400);

  await evaluate(`(() => {
    const buttons = Array.from(document.querySelectorAll('#sheet-foot button'));
    const target = buttons.find((button) => button.textContent.includes('仅已填写'));
    (target || buttons[buttons.length - 1]).click();
    return true;
  })()`);

  await waitFor(() => evaluate("document.querySelector('#sheet-title').textContent === '生成完成'"), 30000, '生成完成');
  await sleep(1500);
  const generated = await evaluate(`({
    rows: document.querySelectorAll('.doc-row').length,
    names: Array.from(document.querySelectorAll('.doc-name')).map((node) => node.textContent),
    message: (document.querySelector('#sheet-body .sheet-text') || {}).textContent
  })`);
  console.log('生成结果:', JSON.stringify(generated));

  const saved = await evaluate(`({
    toast: document.querySelector('#toast').textContent,
    toastVisible: document.querySelector('#toast').classList.contains('show')
  })`);
  console.log('保存提示:', JSON.stringify(saved));
  console.log('控制台错误:', JSON.stringify(cdp.errors));

  cdp.close();

  if (generated.rows !== 3) throw new Error('生成文档数量异常');
  if (imported.count !== '16') throw new Error('导入条数异常');
  console.log('\nANDROID E2E PASSED');
})().catch((error) => {
  console.error('ANDROID E2E FAILED:', error);
  process.exit(1);
});
