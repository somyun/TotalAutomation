const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const background = fs.readFileSync(path.join(__dirname, '../background.js'), 'utf8');
const app = fs.readFileSync(path.join(__dirname, '../app.js'), 'utf8');
const section = (source, from, to) => source.slice(source.indexOf(from), source.indexOf(to, source.indexOf(from)));
const deferred = () => { let resolve; const promise = new Promise(r => resolve = r); return { promise, resolve }; };

function backend({ autoLogin = true, exists = true, employeeId = '123', changePassword = false, delay = null, restoreWorks = true } = {}) {
  const counts = { login: 0, handy: 0, documents: 0, logout: 0 };
  let connected = false;
  const status = () => ({ portal: connected, employeeId: connected ? employeeId : '', diagnosticVersion: 2 });
  const context = vm.createContext({
    PORTAL: 'https://portal.test', counts,
    probePortalSession: async () => connected,
    getSessionStatus: async () => status(),
    sendAccountNativeMessage: async () => ({ exists, autoLogin, credentials: exists ? { employeeId } : null }),
    login: async () => {
      counts.login++;
      if (delay) await delay.promise;
      if (changePassword) return { loginOutcome: 'passwordChangeRequired' };
      connected = true;
      return { employeeId, status: status() };
    },
    prepareHandy: async () => { counts.handy++; return { K: 'new-handy' }; },
    prepareDocumentCabinet: async () => { counts.documents++; return { K: 'new-documents' }; },
    stopHandyNotification() {},
    request: async () => { counts.logout++; connected = false; },
    chrome: {
      cookies: { getAll: async () => [], remove: async () => {}, set: async () => { if (restoreWorks) connected = true; } },
      storage: { local: { remove: async () => {} } },
      tabs: { query: async () => [] }
    }
  });
  vm.runInContext('let automaticLoginPromise = null, sessionRecoveryPromise = null, sessionShutdownPromise = null, sessionRecoveryBlocked = false, sessionRecoveryEpoch = 0, programSessionAttached = false, portalCookieSnapshot = null;', context);
  vm.runInContext(section(background, 'async function autoLoginFromSavedAccount', 'async function sendAccountNativeMessage'), context);
  vm.runInContext(section(background, 'async function logout()', 'async function ensureLanguageCookie'), context);
  return { context, counts };
}

function ui({ recover = true, delay = null, program = true } = {}) {
  const counts = { status: 0, recover: 0, toast: 0, reset: 0 };
  const oldRows = [{ title: 'keep selection' }];
  const elements = { employeeId: { value: '123' }, loginButton: { classList: { toggle() {} } } };
  const state = { sessionConnected: true, handyMeta: { K: 'old' }, documentMeta: { K: 'old' }, handyRows: oldRows };
  const context = vm.createContext({
    state, counts, webViewBridge: program ? {} : null,
    $: id => elements[id],
    document: { querySelectorAll: () => [], querySelector: () => null },
    call: async type => {
      if (type === 'session.status') { counts.status++; return { portal: false }; }
      if (type === 'session.recover') {
        counts.recover++;
        if (delay) await delay.promise;
        if (!recover) throw new Error('비밀번호 확인 실패');
        return { recovered: true, status: { portal: true, employeeId: '123' }, handyMeta: { K: 'new' }, documentMeta: { K: 'new-doc' } };
      }
      return { exists: false };
    },
    resetDocumentDepartmentSelection: () => counts.reset++, resetDocumentList: () => counts.reset++, resetMailList: () => counts.reset++,
    renderHandyRows() {}, renderDocumentRows() {}, restoreSavedLoginFields() {}, showError() {}, selectTab() {},
    toast: () => counts.toast++
  });
  vm.runInContext('let sessionRefreshPromise = null, manualLogout = false;', context);
  vm.runInContext(section(app, 'async function refreshSessionStatus(', 'async function restoreSavedLoginFields'), context);
  return { context, counts, state, oldRows };
}

(async () => {
  const options = { expectedEmployeeId: '123', prepareHandy: true, prepareDocuments: true };
  const snapshot = 'programSessionAttached = true; portalCookieSnapshot = {employeeId:"123",cookies:[{name:"JSESSIONID",value:"fake-test-token",domain:"btcep.humetro.busan.kr",path:"/",session:true,secure:true,httpOnly:true,hostOnly:true,sameSite:"lax",storeId:"0"}]};';
  const cookieOnly = backend({ exists: false, autoLogin: false });
  vm.runInContext(snapshot, cookieOnly.context);
  const concurrent = await Promise.all(Array.from({length:5}, () => cookieOnly.context.recoverPortalSession(options)));
  assert(concurrent.every(result => result.recovered && result.reason === 'cookiesRestored'));
  assert.equal(cookieOnly.counts.login, 0);
  assert.equal(cookieOnly.counts.handy, 1);
  const invalid = backend({restoreWorks:false});
  vm.runInContext(snapshot, invalid.context);
  assert.equal((await invalid.context.recoverPortalSession({...options, credentials:{employeeId:'123',password1:'ignored'}})).reason, 'sessionExpired');
  assert.equal(invalid.counts.login, 0, 'invalid server session never triggers credential login');
  assert.equal(vm.runInContext('portalCookieSnapshot', invalid.context), null);
  const missing = backend();
  assert.equal((await missing.context.recoverPortalSession(options)).reason, 'sessionExpired');
  assert.equal(missing.counts.login, 0);
  const mismatch = backend();
  vm.runInContext(snapshot, mismatch.context);
  assert.equal((await mismatch.context.recoverPortalSession({...options,expectedEmployeeId:'456'})).reason, 'sessionExpired');
  assert.equal(mismatch.counts.login, 0);
  const lifecycle = backend();
  vm.runInContext(snapshot, lifecycle.context);
  await lifecycle.context.stopProgramSession();
  assert.equal(vm.runInContext('portalCookieSnapshot', lifecycle.context), null);
  assert.equal((await lifecycle.context.recoverPortalSession(options)).reason, 'cancelled');
  await lifecycle.context.attachProgramSession();
  vm.runInContext(snapshot, lifecycle.context);
  assert.equal((await lifecycle.context.recoverPortalSession(options)).recovered, true);
  const openBrowser = backend();
  vm.runInContext('chrome.tabs.query = async () => [{url:"https://btcep.humetro.busan.kr/portal/"}]', openBrowser.context);
  assert.equal((await openBrowser.context.logoutIfUnused()).loggedOut, false);
  assert.equal(openBrowser.counts.logout, 0);
  const startupDisabled = backend({autoLogin:false});
  assert.equal((await startupDisabled.context.autoLoginFromSavedAccount('scope')).reason, 'disabled');
  const startupEnabled = backend();
  assert.equal((await startupEnabled.context.autoLoginFromSavedAccount('scope')).loggedIn, true);
  const uiDelay = deferred();
  const u = ui({ delay: uiDelay });
  const uiPending = Array.from({ length: 5 }, () => u.context.refreshSessionStatus('cookie.removed'));
  await new Promise(r => setImmediate(r));
  assert.equal(u.counts.recover, 1);
  assert.equal(u.state.sessionConnected, true, 'UI stays connected during recovery');
  assert.equal(u.state.handyRows, u.oldRows);
  uiDelay.resolve();
  await Promise.all(uiPending);
  assert.equal(u.counts.reset, 0);
  assert.equal(u.counts.toast, 0);
  assert.equal(u.state.handyMeta.K, 'new');
  assert.equal(u.state.documentMeta.K, 'new-doc');
  const failure = ui({ recover: false });
  await failure.context.refreshSessionStatus('cookie.removed');
  await failure.context.refreshSessionStatus('poll.10s');
  assert.equal(failure.counts.recover, 1, 'failed credentials are not retried each poll');
  assert.equal(failure.counts.toast, 1);
  assert.equal(failure.state.sessionConnected, false);
  const manual = ui();
  vm.runInContext('manualLogout = true', manual.context);
  await manual.context.refreshSessionStatus('cookie.removed');
  assert.equal(manual.counts.recover, 0);
  assert.equal(manual.counts.toast, 0);
  const browserOnly = ui({ program: false });
  await browserOnly.context.refreshSessionStatus('cookie.removed');
  assert.equal(browserOnly.counts.recover, 0);
  const workDelay = deferred();
  const dispatched = [];
  const work = vm.createContext({
    extensionRuntime: null, Date,
    state: { sessionConnected: true, handyMeta: { K: 'new' } },
    refreshSessionStatus: async () => workDelay.promise,
    webViewBridge: { postMessage(packet) {
      dispatched.push(packet.message);
      vm.runInContext('webViewPending.get("' + packet.requestId + '").resolve({ok:true,data:"opened"})', work);
    } }
  });
  vm.runInContext('let manualLogout = false, webViewRequestSequence = 0; const webViewPending = new Map();', work);
  vm.runInContext(section(app, 'async function call(', 'async function busy('), work);
  const open = work.call('handy.open', { meta: { K: 'old' } });
  await new Promise(r => setImmediate(r));
  assert.equal(dispatched.length, 0, 'work waits for recovery');
  workDelay.resolve();
  assert.equal(await open, 'opened');
  assert.equal(dispatched.length, 1, 'document operation is sent once');
  assert.equal(dispatched[0].meta.K, 'new', 'uses renewed session metadata');
  vm.runInContext('state.sessionConnected = false', work);
  await assert.rejects(work.call('handy.open'), /로그인이 필요/);
  assert.equal(dispatched.length, 1);
  const loginFields = {
    employeeId: { value: '123' }, password1: { value: 'ephemeral-secret' }, password2: { value: '123456' },
    saveCredentials: { checked: false }, autoLogin: { checked: false }
  };
  const loginUi = vm.createContext({
    webViewBridge: {}, $: id => loginFields[id],
    busy: async (ids, operation) => operation(), toast() {}, refreshSessionStatus: async () => {},
    call: async (type, payload) => {
      assert.equal(payload.rememberCredentials, false);
      assert.equal(payload.autoLogin, false);
      return { employeeId: '123', status: { portal: true } };
    }
  });
  vm.runInContext('let manualLogout = false;', loginUi);
  vm.runInContext(section(app, 'async function login()', 'async function refreshSessionStatus('), loginUi);
  await loginUi.login();

  assert.equal(loginFields.password1.value, '', 'visible password is cleared');
  const initCalls = [];
  const initFields = {};
  const initUi = vm.createContext({
    webViewBridge: {}, state: { sessionConnected: true }, $: id => initFields[id] ||= {},
    call: async type => {
      initCalls.push(type);
      if (type === 'session.status') return { portal: true, employeeId: '123' };
      return { exists: false };
    }, refreshSessionStatus: async () => {}
  });
  vm.runInContext('let recoverySetupNeeded = false;', initUi);
  vm.runInContext(section(app, 'async function initialize()', 'async function updateAccountPreferences'), initUi);
  await initUi.initialize();
  assert.equal(initCalls[0], 'session.attach', 'program lifecycle attaches before browser session adoption');
  console.log('Passed: cookie-only recovery, no credential fallback, lifecycle reset, startup auto-login, UI preservation and request gating.');
})().catch(error => { console.error(error); process.exitCode = 1; });
