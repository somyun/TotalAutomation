// 업무일지 목록이 통합로그인 화면으로 넘어갔을 때 login_required를 돌려주고, 재시도 시 같은 탭을 쓰는지 확인한다.
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const background = fs.readFileSync(path.join(__dirname, '../background.js'), 'utf8');
const section = (from, to) => background.slice(background.indexOf(from), background.indexOf(to, background.indexOf(from)));

const LIST_URL = 'http://ep.humetro.busan.kr/irj/portal?NavigationTarget=x';

function browser({ landing, passwordField = false, bookDone = false }) {
  const tabs = new Map();
  let nextId = 10;
  const created = [];
  const chrome = {
    windows: {
      getAll: async () => [{ id: 1, focused: true }],
      update: async () => {},
      create: async () => { const id = nextId++; tabs.set(id, { id, url: 'about:blank', status: 'complete', windowId: 2 }); return { tabs: [{ id }] }; }
    },
    tabs: {
      create: async () => { const id = nextId++; const tab = { id, url: 'about:blank', status: 'complete', windowId: 1 }; tabs.set(id, tab); created.push(id); return tab; },
      get: async (id) => { if (!tabs.has(id)) throw new Error('no tab'); return { ...tabs.get(id) }; },
      update: async (id, props) => { const tab = tabs.get(id); if (props.url) { tab.url = props.url === LIST_URL ? landing : props.url; tab.status = 'complete'; } return tab; },
      query: async () => []
    },
    webNavigation: { onCommitted: { addListener() {}, removeListener() {} } },
    scripting: {
      executeScript: async ({ func }) => {
        const source = String(func);
        if (source.includes('__taBookDone')) return [{ result: bookDone }];
        if (source.includes('j_password')) return [{ result: passwordField }];
        return [{ result: { state: 'outer_iframe_missing' } }];
      }
    }
  };
  return { chrome, tabs, created };
}

function load(env) {
  const context = vm.createContext({ chrome: env.chrome, Date, setTimeout, Promise, Number, String, Boolean, Math, console,
    base64Utf8Decode: (v) => Buffer.from(v, 'base64').toString('utf8'), lastWorkLogPopupTabId: 0 });
  vm.runInContext('const WORKLOG_LIST_URL_PATTERN = /^http:\\/\\/ep\\.humetro\\.busan\\.kr\\/irj\\/portal\\?/i;', context);
  vm.runInContext(section('async function openWorkLogWindow', 'const WORKLOG_REG_ACTION'), context);
  vm.runInContext(section('function createLoginWatcher', 'function collectWorkLogForm'), context);
  vm.runInContext(section('function delay(', '// --- 업무일지 상세창(WorkLogReg) 입력'), context);
  context.installBookschHook = () => {};
  context.collectWorkLogForm = () => {};
  return context;
}

(async () => {
  const params = { listUrl: LIST_URL, mode: 'mod', iljino: 'A1', fakeBody: Buffer.from('x').toString('base64') };

  // 통합포털 로그인 화면으로 이동: 15초를 기다리지 않고 login_required
  let env = browser({ landing: 'https://btcep.humetro.busan.kr/user/login.face?destination=%2Fportal%2F' });
  let ctx = load(env);
  let started = Date.now();
  let result = await ctx.openWorkLogWindow(params);
  assert.equal(result.state, 'login_required');
  assert.ok(Date.now() - started < 4000, 'login 화면은 바로 감지해야 한다');
  const firstTab = result.tabId;

  // 재시도: 같은 탭을 다시 사용(새 탭을 만들지 않음)
  result = await ctx.openWorkLogWindow({ ...params, tabId: firstTab });
  assert.equal(result.tabId, firstTab);
  assert.equal(env.created.length, 1);

  // EP 로그온 화면(주소 그대로, 비밀번호 입력란)
  env = browser({ landing: LIST_URL.replace('?', '?login=1&'), passwordField: true });
  env.chrome.tabs.update = async (id, props) => { const tab = env.tabs.get(id); if (props.url) tab.url = props.url; return tab; };
  ctx = load(env);
  result = await ctx.openWorkLogWindow(params);
  assert.equal(result.state, 'login_required');

  // 정상 목록: 로그인으로 오인하지 않음
  env = browser({ landing: LIST_URL, bookDone: true });
  ctx = load(env);
  result = await ctx.openWorkLogWindow({ ...params, skipPopup: true });
  assert.equal(result.state, 'list_ready');
  assert.equal(result.fulfilled, true);

  console.log('worklog-login: ok');
})().catch((error) => { console.error(error); process.exit(1); });
