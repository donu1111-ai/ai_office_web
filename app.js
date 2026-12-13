/* AI 비서실 — 프론트엔드
 * - 구글 로그인(GIS) → relay 서버에서 24시간 세션 토큰 발급
 * - 세션 토큰은 sessionStorage에만 저장 (localStorage 사용 안 함)
 * - 비밀값 없음: config.js의 GOOGLE_CLIENT_ID, RELAY_BASE_URL만 사용
 */
(function () {
  'use strict';

  var CONFIG = window.AI_OFFICE_CONFIG || {};
  var SESSION_KEY = 'ai_office_session';
  var MODE_KEY = 'ai_office_room_mode';
  var TURNS_KEY = 'ai_office_room_turns';
  var ASK_KEY = 'ai_office_room_ask';
  var JOIN_KEY = 'ai_office_room_join';
  var DESK_POLL_MS = 25000;
  var ROOM_POLL_MS = 28000;
  var FAST_POLL_MS = 4000;
  var CACHE_KEYS = { desk: 'ai_office_feed_cache_desk_v1', room: 'ai_office_feed_cache_room_v1' };
  var CACHE_LIMIT = 200;
  var MEETING_HEADER = /^\s*\[자동 회의\s*\d+\s*\/\s*\d+\]\s*주제\s*:\s*/;
  var PLACEHOLDERS = {
    single: '메타 뮤즈에게 한 번만 물어볼 내용을 적어 주세요',
    geminiSingle: '제미나이에게 한 번만 물어볼 내용을 적어 주세요',
    meeting: '회의 주제를 적어 주세요 (예: 12월 올리브영 프로모션 기획)'
  };
  var DESK_PLACEHOLDERS = {
    pickle: '피클AI에게 지시할 내용을 적어 주세요',
    muse: '메타 뮤즈에게 지시할 내용을 적어 주세요',
    gemini: '제미나이에게 지시할 내용을 적어 주세요'
  };
  var SPEAKERS = {
    pickle: { name: '피클AI', avatar: '🐟', cls: 'pickle' },
    muse: { name: '메타 뮤즈', avatar: '🎼', cls: 'muse' },
    gemini: { name: '제미나이', avatar: '✨', cls: 'gemini' }
  };
  // 회의 참여자 순서(표시 순서 = 발언 순서). 기본은 메타 뮤즈 → 피클AI.
  var JOIN_ORDER = ['agent-room', 'pickle', 'gemini'];

  var dom = {
    loginScreen: document.getElementById('login-screen'),
    appScreen: document.getElementById('app-screen'),
    gsiButton: document.getElementById('gsi-button'),
    loginNotice: document.getElementById('login-notice'),
    userEmail: document.getElementById('user-email'),
    logoutButton: document.getElementById('logout-button'),
    tabs: Array.prototype.slice.call(document.querySelectorAll('.tab')),
    tabDesk: document.getElementById('tab-desk'),
    tabRoom: document.getElementById('tab-room'),
    deskList: document.getElementById('desk-list'),
    deskEmpty: document.getElementById('desk-empty'),
    deskForm: document.getElementById('desk-form'),
    deskInput: document.getElementById('desk-input'),
    deskSend: document.getElementById('desk-send'),
    deskStatus: document.getElementById('desk-status'),
    deskTargets: document.getElementById('desk-targets'),
    geminiNotice: document.getElementById('gemini-notice'),
    roomList: document.getElementById('room-list'),
    roomEmpty: document.getElementById('room-empty'),
    roomForm: document.getElementById('room-form'),
    roomInput: document.getElementById('room-input'),
    roomSend: document.getElementById('room-send'),
    roomStatus: document.getElementById('room-status'),
    roomModes: document.getElementById('room-modes'),
    turnPills: document.getElementById('turn-pills'),
    joinRow: document.getElementById('join-row'),
    joinPills: document.getElementById('join-pills'),
    askRow: document.getElementById('ask-row'),
    askTargets: document.getElementById('ask-targets'),
    tidyButton: document.getElementById('tidy-button'),
    restoreButton: document.getElementById('restore-button'),
    clearCache: document.getElementById('clear-cache')
  };

  var state = {
    session: null,
    deskItems: {},
    roomItems: {},
    order: 0,
    deskTarget: 'pickle',
    roomMode: 'single',
    roomTurns: 4,
    askTarget: 'muse',
    joins: { 'agent-room': true, pickle: true, gemini: false },
    geminiConfigured: null,
    tidy: false,
    activeTab: 'desk',
    deskTimer: null,
    roomTimer: null,
    sending: false,
    signingIn: false,
    lastSync: { desk: null, room: null },
    serverSeen: { desk: [], room: [] },
    loggingOut: false
  };

  // ── 유틸 ───────────────────────────────────────────────────
  function el(tag, className, text) {
    var node = document.createElement(tag);
    if (className) node.className = className;
    if (text !== undefined && text !== null) node.textContent = text;
    return node;
  }

  function formatTime(iso) {
    var date = iso ? new Date(iso) : new Date();
    if (isNaN(date.getTime())) return '';
    var hours = date.getHours();
    var minutes = String(date.getMinutes()).padStart(2, '0');
    var suffix = hours < 12 ? '오전' : '오후';
    var display = hours % 12 === 0 ? 12 : hours % 12;
    return suffix + ' ' + display + ':' + minutes;
  }

  // 내보내기 버튼(복사·.md·PDF). export.js 가 없으면 앱은 그대로 동작한다.
  function exportBar(entry, title, end) {
    if (!window.OfficeExport) return null;
    return window.OfficeExport.messageBar({ entry: entry, title: title, end: !!end });
  }

  function formatClock(date) {
    if (!date) return '';
    return String(date.getHours()).padStart(2, '0') + ':' +
      String(date.getMinutes()).padStart(2, '0') + ':' +
      String(date.getSeconds()).padStart(2, '0');
  }

  function ordered(store) {
    return Object.keys(store)
      .map(function (key) { return store[key]; })
      .sort(function (a, b) { return (a._order || 0) - (b._order || 0); });
  }

  // 서버의 source(web/agent-room/pickle/gemini)를 화면 발신자 키로 바꿉니다.
  function sourceKey(item) {
    var source = item && item.source;
    if (source === 'pickle') return 'pickle';
    if (source === 'gemini') return 'gemini';
    return 'muse';
  }

  function speakerLabel(item) {
    var speaker = SPEAKERS[sourceKey(item)];
    return speaker.avatar + ' ' + speaker.name;
  }

  // 제미나이가 답하는 중이면 짧은 간격으로 다시 확인합니다.
  function pollDelay(store, base) {
    var waitingNow = ordered(store).some(function (item) {
      return waiting(item) && sourceKey(item) === 'gemini';
    });
    return waitingNow ? FAST_POLL_MS : base;
  }

  function mergeItems(store, items, channel) {
    var changed = false;
    (items || []).forEach(function (item) {
      if (!item || !item.id) return;
      var prev = store[item.id];
      var order = prev && prev._order ? prev._order : ++state.order;
      var next = Object.assign({}, item, { _order: order });
      if (!prev || JSON.stringify(withoutOrder(prev)) !== JSON.stringify(withoutOrder(next))) changed = true;
      store[item.id] = next;
    });
    var keys = Object.keys(store);
    if (keys.length > CACHE_LIMIT) {
      ordered(store).slice(0, keys.length - CACHE_LIMIT).forEach(function (item) {
        delete store[item.id];
        changed = true;
      });
    }
    if (channel && changed) persist(channel, store);
    return changed;
  }

  function clearPanel(node, keep) {
    Array.prototype.slice.call(node.children).forEach(function (child) {
      if (child !== keep) node.removeChild(child);
    });
  }

  function configProblems() {
    var problems = [];
    var clientId = String(CONFIG.GOOGLE_CLIENT_ID || '').trim();
    var base = String(CONFIG.RELAY_BASE_URL || '').trim();
    if (!clientId || clientId.indexOf('YOUR_') === 0) problems.push('GOOGLE_CLIENT_ID');
    if (!base || base.indexOf('https://YOUR_') === 0 || base.indexOf('YOUR_') === 0) problems.push('RELAY_BASE_URL');
    return problems;
  }

  // ── API ────────────────────────────────────────────────────
  function ApiError(status, message) {
    this.status = status;
    this.message = message;
  }

  function relayUrl(path, query) {
    var base = String(CONFIG.RELAY_BASE_URL || '').trim().replace(/\/+$/, '');
    if (!base || base.indexOf('YOUR_') === 0) {
      throw new ApiError(0, 'config.js의 RELAY_BASE_URL이 비어 있어요.');
    }
    var url = base + path;
    if (query) {
      var params = [];
      Object.keys(query).forEach(function (key) {
        var value = query[key];
        if (value === undefined || value === null || value === '') return;
        params.push(encodeURIComponent(key) + '=' + encodeURIComponent(value));
      });
      if (params.length) url += (url.indexOf('?') >= 0 ? '&' : '?') + params.join('&');
    }
    return url;
  }

  async function api(path, options) {
    options = options || {};
    var headers = { Accept: 'application/json' };
    var auth = options.auth || 'session';
    if (options.body !== undefined) headers['Content-Type'] = 'application/json';
    if (auth === 'session') {
      if (!state.session || !state.session.token) throw new ApiError(401, '로그인이 필요해요.');
      headers.Authorization = 'Bearer ' + state.session.token;
    }

    var response;
    try {
      response = await fetch(relayUrl(path, options.query), {
        method: options.method || 'GET',
        headers: headers,
        body: options.body !== undefined ? JSON.stringify(options.body) : undefined,
        cache: 'no-store'
      });
    } catch (error) {
      throw new ApiError(0, '서버에 연결하지 못했어요. 잠시 뒤 다시 시도해 주세요.');
    }

    var data = null;
    try { data = await response.json(); } catch (error) { data = null; }

    if (response.status === 401 && auth === 'session') {
      handleUnauthorized();
    }
    if (!response.ok) {
      var detail = data && (data.detail || data.message);
      if (Array.isArray(detail)) {
        detail = detail.map(function (entry) { return entry.msg || String(entry); }).join(', ');
      }
      var message = detail || ('요청에 실패했어요 (' + response.status + ')');
      if (response.status === 429) message = '요청이 너무 많아요. 잠시 뒤 다시 시도해 주세요.';
      throw new ApiError(response.status, message);
    }
    return data || {};
  }

  // ── 세션 ───────────────────────────────────────────────────
  function readSession() {
    try {
      var raw = sessionStorage.getItem(SESSION_KEY);
      if (!raw) return null;
      var parsed = JSON.parse(raw);
      if (!parsed || !parsed.token) return null;
      if (parsed.exp && parsed.exp < Date.now() / 1000) return null;
      return parsed;
    } catch (error) {
      return null;
    }
  }

  function writeSession(session) {
    try { sessionStorage.setItem(SESSION_KEY, JSON.stringify(session)); } catch (error) { /* 무시 */ }
  }

  function clearSession() {
    try { sessionStorage.removeItem(SESSION_KEY); } catch (error) { /* 무시 */ }
  }

  function readPref(key, fallback) {
    try {
      var value = sessionStorage.getItem(key);
      return value === null ? fallback : value;
    } catch (error) {
      return fallback;
    }
  }

  function writePref(key, value) {
    try { sessionStorage.setItem(key, value); } catch (error) { /* 무시 */ }
  }

  // ── 기기 저장(대화 기록) ──────────────────────────────────
  // 서버(Render 무료)가 재배포·슬립으로 기록을 잃어도 이 브라우저에 남은 기록을
  // 먼저 보여 주고, 서버 응답과 id 기준으로 합칩니다.
  function validItem(item) {
    return !!item && typeof item === 'object' && !!item.id;
  }

  function cacheKey(channel) {
    return channel === 'room' ? CACHE_KEYS.room : CACHE_KEYS.desk;
  }

  function readCache(channel) {
    try {
      var raw = localStorage.getItem(cacheKey(channel));
      if (!raw) return [];
      var parsed = JSON.parse(raw);
      if (!Array.isArray(parsed)) return [];
      return parsed.filter(validItem).slice(-CACHE_LIMIT);
    } catch (error) {
      return [];
    }
  }

  function writeCache(channel, items) {
    var key = cacheKey(channel);
    if (!items.length) {
      try { localStorage.removeItem(key); } catch (error) { /* 무시 */ }
      return true;
    }
    var list = items;
    for (var attempt = 0; attempt < 10; attempt++) {
      try {
        localStorage.setItem(key, JSON.stringify(list));
        return true;
      } catch (error) {
        // 저장 공간이 모자라면 오래된 쪽부터 절반씩 덜어 다시 시도합니다.
        if (list.length <= 1) return false;
        list = list.slice(Math.floor(list.length / 2));
      }
    }
    return false;
  }

  function dropCache() {
    Object.keys(CACHE_KEYS).forEach(function (channel) {
      try { localStorage.removeItem(CACHE_KEYS[channel]); } catch (error) { /* 무시 */ }
    });
  }

  function timeOf(item) {
    var ms = item && item.created_at ? Date.parse(item.created_at) : NaN;
    return isNaN(ms) ? 0 : ms;
  }

  // 기기에 남은 '대기 중' 기록이 너무 오래됐으면 아직 기다리는 중으로 치지 않습니다
  // (서버가 비워져 답이 오지 않을 항목이 상태·폴링을 계속 대기로 묶어 두는 것을 막음).
  function waiting(item) {
    if (!item || item.status !== 'pending') return false;
    var created = timeOf(item);
    return !created || Date.now() - created < 30 * 60 * 1000;
  }

  function withoutOrder(item) {
    var copy = Object.assign({}, item);
    delete copy._order;
    return copy;
  }

  function persist(channel, store) {
    writeCache(channel, ordered(store).map(withoutOrder));
  }

  // 저장된 기록을 서버 응답 전에 먼저 화면 상태에 올립니다.
  function hydrate(channel) {
    var store = channel === 'room' ? state.roomItems : state.deskItems;
    if (Object.keys(store).length) return;
    var cached = readCache(channel);
    if (!cached.length) return;
    cached.sort(function (a, b) { return timeOf(a) - timeOf(b); });
    cached.forEach(function (item) {
      var copy = Object.assign({}, item);
      copy._order = ++state.order;
      store[copy.id] = copy;
    });
  }

  // ── 화면 전환 ──────────────────────────────────────────────
  function showLogin(message) {
    stopPolling();
    dom.appScreen.hidden = true;
    dom.loginScreen.hidden = false;
    dom.loginNotice.hidden = !message;
    dom.loginNotice.textContent = message || '';
    initGoogle();
  }

  function enterApp() {
    dom.loginScreen.hidden = true;
    dom.appScreen.hidden = false;
    dom.userEmail.textContent = state.session && state.session.email ? state.session.email : '';
    state.activeTab = 'desk';
    syncTabs();
    // 서버 응답을 기다리는 동안 기기에 저장된 기록부터 보여 줍니다.
    hydrate('desk');
    hydrate('room');
    renderDesk();
    renderRoom(false);
    loadHealth();
    startDeskPolling();
    syncDesk();
  }

  // ── 제미나이 설정 상태 ────────────────────────────────────
  async function loadHealth() {
    try {
      var data = await api('/health', { auth: 'none' });
      state.geminiConfigured = !data || data.gemini_configured !== false;
    } catch (error) {
      state.geminiConfigured = null; // 확인하지 못했으면 안내를 띄우지 않는다.
    }
    renderGeminiNotice();
    applyDeskTarget();
    applyAskTarget();
    applyJoins();
  }

  function renderGeminiNotice() {
    if (!dom.geminiNotice) return;
    dom.geminiNotice.hidden = state.geminiConfigured !== false;
  }

  function markGeminiMissing(error) {
    if (!error || error.status !== 503) return;
    state.geminiConfigured = false;
    renderGeminiNotice();
    applyDeskTarget();
    applyAskTarget();
    applyJoins();
  }

  function handleUnauthorized() {
    if (state.loggingOut) return;
    state.loggingOut = true;
    state.session = null;
    clearSession();
    showLogin('세션이 만료됐어요. 다시 로그인해 주세요.');
    setTimeout(function () { state.loggingOut = false; }, 800);
  }

  // ── 구글 로그인 ────────────────────────────────────────────
  function waitForGoogle(timeoutMs) {
    return new Promise(function (resolve, reject) {
      var started = Date.now();
      var timer = setInterval(function () {
        if (window.google && window.google.accounts && window.google.accounts.id) {
          clearInterval(timer);
          resolve(window.google);
        } else if (Date.now() - started > (timeoutMs || 12000)) {
          clearInterval(timer);
          reject(new Error('구글 로그인 스크립트를 불러오지 못했어요.'));
        }
      }, 200);
    });
  }

  function showSetupNeeded(problems) {
    dom.gsiButton.classList.add('is-missing');
    dom.gsiButton.innerHTML = '';
    dom.gsiButton.appendChild(el('p', null, 'config.js 설정이 아직 비어 있어요.'));
    problems.forEach(function (name) {
      var line = el('p', null, '· ' + name + ' 값을 채워 주세요.');
      dom.gsiButton.appendChild(line);
    });
    dom.gsiButton.appendChild(el('p', null, 'GitHub Pages에 올린 뒤 새로고침하면 로그인 버튼이 나타나요.'));
  }

  function initGoogle() {
    var problems = configProblems();
    if (problems.length) {
      showSetupNeeded(problems);
      return;
    }
    dom.gsiButton.classList.remove('is-missing');
    dom.gsiButton.innerHTML = '';
    waitForGoogle().then(function (google) {
      google.accounts.id.initialize({
        client_id: String(CONFIG.GOOGLE_CLIENT_ID).trim(),
        callback: onCredential,
        auto_select: false,
        cancel_on_tap_outside: true
      });
      google.accounts.id.renderButton(dom.gsiButton, {
        type: 'standard',
        theme: 'outline',
        size: 'large',
        text: 'signin_with',
        shape: 'pill',
        logo_alignment: 'left',
        locale: 'ko',
        width: 280
      });
    }).catch(function () {
      dom.loginNotice.hidden = false;
      dom.loginNotice.textContent = '구글 로그인 스크립트를 불러오지 못했어요. 새로고침해 주세요.';
    });
  }

  async function onCredential(response) {
    if (state.signingIn) return;
    state.signingIn = true;
    dom.loginNotice.hidden = true;
    try {
      var data = await api('/api/auth/google', {
        method: 'POST',
        auth: 'none',
        body: { credential: response.credential }
      });
      state.session = {
        token: data.token,
        email: data.email,
        exp: Math.floor(Date.now() / 1000) + (data.expires_in || 86400)
      };
      writeSession(state.session);
      state.deskItems = {};
      state.roomItems = {};
      enterApp();
    } catch (error) {
      dom.loginNotice.hidden = false;
      dom.loginNotice.textContent = error.status === 403
        ? '허용되지 않은 계정이에요. 등록된 구글 계정으로 로그인해 주세요.'
        : (error.message || '로그인에 실패했어요.');
    } finally {
      state.signingIn = false;
    }
  }

  function signOut() {
    state.session = null;
    clearSession();
    state.deskItems = {};
    state.roomItems = {};
    state.serverSeen = { desk: [], room: [] };
    showLogin('');
    try {
      if (window.google && window.google.accounts && window.google.accounts.id) {
        window.google.accounts.id.disableAutoSelect();
      }
    } catch (error) { /* 무시 */ }
  }

  // ── 기기 기록 지우기(두 번 클릭 확인) ─────────────────────
  var clearTimer = null;

  function resetClearCache() {
    clearTimeout(clearTimer);
    clearTimer = null;
    if (!dom.clearCache) return;
    dom.clearCache.textContent = '기록 지우기';
    dom.clearCache.classList.remove('is-armed');
  }

  function tapClearCache() {
    if (!dom.clearCache) return;
    if (!clearTimer) {
      dom.clearCache.textContent = '정말 지울까요?';
      dom.clearCache.classList.add('is-armed');
      clearTimer = setTimeout(resetClearCache, 5000);
      return;
    }
    resetClearCache();
    dropCache();
    // 이 기기에만 저장된 기록을 지우고, 서버가 준 항목만 남깁니다.
    ['desk', 'room'].forEach(function (channel) {
      var store = channel === 'room' ? state.roomItems : state.deskItems;
      Object.keys(store).forEach(function (id) { delete store[id]; });
      mergeItems(store, state.serverSeen[channel], null);
    });
    renderDesk();
    renderRoom(false);
  }

  // ── 탭 ────────────────────────────────────────────────────
  function syncTabs() {
    dom.tabs.forEach(function (tab) {
      var active = tab.getAttribute('data-tab') === state.activeTab;
      tab.classList.toggle('is-active', active);
      tab.setAttribute('aria-selected', active ? 'true' : 'false');
    });
    dom.tabDesk.hidden = state.activeTab !== 'desk';
    dom.tabRoom.hidden = state.activeTab !== 'room';
    dom.tabDesk.classList.toggle('is-active', state.activeTab === 'desk');
    dom.tabRoom.classList.toggle('is-active', state.activeTab === 'room');
  }

  function switchTab(tab) {
    if (state.activeTab === tab) return;
    state.activeTab = tab;
    stopPolling();
    syncTabs();
    if (tab === 'desk') {
      syncDesk();
      startDeskPolling();
      dom.deskInput.focus();
    } else {
      syncRoom(true);
      startRoomPolling();
      dom.roomInput.focus();
    }
  }

  // ── 폴링 ──────────────────────────────────────────────────
  function stopPolling() {
    clearTimeout(state.deskTimer);
    clearTimeout(state.roomTimer);
    state.deskTimer = null;
    state.roomTimer = null;
  }

  function startDeskPolling() {
    clearTimeout(state.deskTimer);
    state.deskTimer = setTimeout(function () {
      syncDesk().then(function () {
        if (state.activeTab === 'desk' && state.session) startDeskPolling();
      });
    }, pollDelay(state.deskItems, DESK_POLL_MS));
  }

  function startRoomPolling() {
    clearTimeout(state.roomTimer);
    state.roomTimer = setTimeout(function () {
      syncRoom().then(function () {
        if (state.activeTab === 'room' && state.session) startRoomPolling();
      });
    }, pollDelay(state.roomItems, ROOM_POLL_MS));
  }

  // ── 동기화 ────────────────────────────────────────────────
  async function syncDesk() {
    if (!state.session) return;
    try {
      var data = await api('/api/agent-chat/feed', {
        query: { channel: 'desk', limit: 150 }
      });
      mergeItems(state.deskItems, data.items, 'desk');
      state.serverSeen.desk = (data.items || []).filter(validItem).map(withoutOrder);
      state.lastSync.desk = new Date();
      renderDesk();
      ackDisplayed(state.deskItems, 'desk');
      setStatus(dom.deskStatus, '', false);
    } catch (error) {
      if (error.status !== 401) setStatus(dom.deskStatus, error.message, true);
    }
    if (state.activeTab === 'desk') updateDeskStatus();
  }

  async function syncRoom(forceScroll) {
    if (!state.session) return;
    try {
      var data = await api('/api/agent-chat/feed', {
        query: { channel: 'room', limit: 150 }
      });
      mergeItems(state.roomItems, data.items, 'room');
      state.serverSeen.room = (data.items || []).filter(validItem).map(withoutOrder);
      state.lastSync.room = new Date();
      renderRoom(forceScroll);
      ackDisplayed(state.roomItems, 'room');
      setStatus(dom.roomStatus, '', false);
    } catch (error) {
      if (error.status !== 401) setStatus(dom.roomStatus, error.message, true);
    }
    if (state.activeTab === 'room') updateRoomStatus();
  }

  async function ackDisplayed(store, channel) {
    var ids = ordered(store)
      .filter(function (item) { return item.status === 'done' && !item.acked; })
      .map(function (item) { return item.id; })
      .slice(0, 50);
    if (!ids.length) return;
    try {
      var data = await api('/api/muse-chat/ack', { method: 'POST', body: { ids: ids } });
      if (data && data.ok) {
        ids.forEach(function (id) { if (store[id]) store[id].acked = true; });
        persist(channel, store);
      }
    } catch (error) { /* 다음 폴링에서 다시 시도 */ }
  }

  // ── 상태줄 ────────────────────────────────────────────────
  function setStatus(node, message, isError) {
    if (!node) return;
    if (message) {
      node.textContent = message;
      node.classList.toggle('is-error', !!isError);
      node.classList.remove('is-waiting');
    }
  }

  function updateDeskStatus() {
    var pending = ordered(state.deskItems).filter(waiting).length;
    dom.deskStatus.classList.remove('is-error');
    if (pending > 0) {
      dom.deskStatus.textContent = '답변을 기다리고 있어요 · 25초마다 확인해요';
      dom.deskStatus.classList.add('is-waiting');
    } else {
      var clock = state.lastSync.desk ? ' · 마지막 확인 ' + formatClock(state.lastSync.desk) : '';
      dom.deskStatus.textContent = '25초마다 새 답변을 확인해요' + clock;
      dom.deskStatus.classList.remove('is-waiting');
    }
  }

  function updateRoomStatus() {
    var items = ordered(state.roomItems);
    var pending = items.filter(waiting);
    dom.roomStatus.classList.remove('is-error');
    if (pending.length) {
      var latest = pending[pending.length - 1];
      var isMeeting = (latest.max_turns || 1) > 1;
      dom.roomStatus.textContent = isMeeting
        ? '다음 답변을 기다려요 · 회의 ' + latest.turn_index + '/' + latest.max_turns
        : '다음 답변을 기다려요';
      dom.roomStatus.classList.add('is-waiting');
    } else {
      var clock = state.lastSync.room ? ' · 마지막 확인 ' + formatClock(state.lastSync.room) : '';
      dom.roomStatus.textContent = '28초마다 새 메시지를 확인해요' + clock;
      dom.roomStatus.classList.remove('is-waiting');
    }
  }

  // 화면 전체 내보내기용 — 답변이 끝난 지시만, 보낸 순서대로.
  function deskEntries() {
    return ordered(state.deskItems).filter(function (item) {
      return item.status === 'done' && item.reply;
    }).map(function (item) {
      return {
        who: SPEAKERS[sourceKey(item)].name,
        role: sourceKey(item),
        time: formatTime(item.created_at),
        question: item.message || '',
        text: item.reply || ''
      };
    });
  }

  // 화면 전체 내보내기용 — 내가 보낸 말과 답변을 시간 순서대로(중계 줄은 뺀다).
  function roomEntries() {
    var out = [];
    ordered(state.roomItems).forEach(function (item) {
      var maxTurns = item.max_turns || 1;
      var turn = item.turn_index || 0;
      var badge = maxTurns > 1 ? '회의 ' + Math.max(1, turn) + '/' + maxTurns : '';
      if (!item.relay && turn <= 1 && item.message) {
        out.push({ who: '나', role: 'me', time: formatTime(item.created_at), text: displayTopic(item) });
      }
      if (item.status === 'done' && item.reply) {
        var speaker = speakerOf(item);
        out.push({
          who: speaker.name,
          role: sourceKey(item),
          time: formatTime(item.replied_at || item.created_at),
          text: item.reply,
          badge: badge
        });
      }
    });
    return out;
  }

  // ── 비서실 지시 렌더 ──────────────────────────────────────
  function renderDesk() {
    var items = ordered(state.deskItems).reverse();
    clearPanel(dom.deskList, dom.deskEmpty);
    dom.deskEmpty.hidden = items.length > 0;
    items.forEach(function (item) {
      dom.deskList.appendChild(deskCard(item));
    });
    if (dom.deskExport) dom.deskExport.refresh();
  }

  function deskCard(item) {
    var card = el('article', 'desk-card');
    var head = el('div', 'desk-head');

    var target = sourceKey(item);
    var who = el('span', 'who who-' + target, speakerLabel(item));
    head.appendChild(who);

    var isDone = item.status === 'done';
    head.appendChild(el('span', 'badge ' + (isDone ? 'badge-done' : 'badge-pending'),
      isDone ? '답변 완료' : '답변 대기'));
    head.appendChild(el('time', null, formatTime(item.created_at)));
    card.appendChild(head);

    card.appendChild(el('p', 'desk-q', item.message || ''));

    var answer = el('div', 'desk-a');
    if (isDone) {
      answer.textContent = item.reply || '(빈 답변)';
    } else {
      answer.classList.add('is-waiting');
      answer.textContent = '답변을 기다리고 있어요…';
    }
    card.appendChild(answer);

    if (isDone) {
      var bar = exportBar({
        who: SPEAKERS[target].name,
        role: target,
        time: formatTime(item.created_at),
        question: item.message || '',
        text: item.reply || ''
      }, SPEAKERS[target].name + ' 답변', true);
      if (bar) card.appendChild(bar);
    }
    return card;
  }

  // ── 채팅방 렌더 ───────────────────────────────────────────
  function speakerOf(item) {
    return SPEAKERS[sourceKey(item)];
  }

  function displayTopic(item) {
    var message = String(item.message || '');
    var stripped = message.replace(MEETING_HEADER, '');
    return stripped || String(item.topic || '');
  }

  function meetingBadgeText(item) {
    var maxTurns = item.max_turns || 1;
    if (maxTurns <= 1) return '';
    return '회의 ' + (item.turn_index || 1) + '/' + maxTurns;
  }

  function renderRoom(forceScroll) {
    var list = dom.roomList;
    var atBottom = list.scrollHeight - list.scrollTop - list.clientHeight < 90;
    var items = ordered(state.roomItems);

    clearPanel(list, dom.roomEmpty);
    dom.roomEmpty.hidden = items.length > 0;
    list.appendChild(el('div', 'chat-spacer'));

    items.forEach(function (item) {
      var badge = meetingBadgeText(item);
      var isTopic = !item.relay && (item.turn_index || 0) <= 1;

      if (isTopic) {
        list.appendChild(myRow(displayTopic(item), badge, item));
      } else if (item.relay && !state.tidy) {
        list.appendChild(relayRow(item));
      }

      if (item.status === 'done' && item.reply) {
        list.appendChild(answerRow(item, badge));
      } else if (item.status === 'pending' && !item.relay) {
        list.appendChild(typingRow(item));
      }
    });

    updateRoomStatus();
    updateTidyButtons();
    if (dom.roomExport) dom.roomExport.refresh();
    if (forceScroll || atBottom) {
      list.scrollTop = list.scrollHeight;
    }
  }

  function myRow(text, badgeText, item) {
    var row = el('div', 'row right');
    row.appendChild(el('div', 'avatar me', '🙂'));
    var col = el('div', 'col');
    var meta = el('div', 'meta');
    meta.appendChild(el('span', 'name', '나'));
    if (badgeText) meta.appendChild(el('span', 'meeting-badge', badgeText));
    col.appendChild(meta);
    col.appendChild(el('div', 'bubble me', text));
    col.appendChild(el('div', 'time', formatTime(item.created_at)));
    row.appendChild(col);
    return row;
  }

  function answerRow(item, badgeText) {
    var speaker = speakerOf(item);
    var row = el('div', 'row left');
    row.appendChild(el('div', 'avatar ' + speaker.cls, speaker.avatar));
    var col = el('div', 'col');
    var meta = el('div', 'meta');
    meta.appendChild(el('span', 'name', speaker.name));
    if (badgeText) meta.appendChild(el('span', 'meeting-badge', badgeText));
    col.appendChild(meta);
    col.appendChild(el('div', 'bubble ' + speaker.cls, item.reply || ''));
    col.appendChild(el('div', 'time', formatTime(item.replied_at || item.created_at)));
    var bar = exportBar({
      who: speaker.name,
      role: sourceKey(item),
      time: formatTime(item.replied_at || item.created_at),
      text: item.reply || '',
      badge: badgeText || ''
    }, speaker.name + ' 답변');
    if (bar) col.appendChild(bar);
    row.appendChild(col);
    return row;
  }

  function typingRow(item) {
    var speaker = speakerOf(item);
    var row = el('div', 'row left');
    row.appendChild(el('div', 'avatar ' + speaker.cls, speaker.avatar));
    var col = el('div', 'col');
    var meta = el('div', 'meta');
    meta.appendChild(el('span', 'name', speaker.name));
    col.appendChild(meta);
    var bubble = el('div', 'bubble typing');
    bubble.appendChild(el('span'));
    bubble.appendChild(el('span'));
    bubble.appendChild(el('span'));
    col.appendChild(bubble);
    row.appendChild(col);
    return row;
  }

  // 2턴 이후 중계문: 노란 말풍선 대신 가운데 한 줄 배지
  function relayRow(item) {
    var speaker = speakerOf(item);
    var maxTurns = item.max_turns || 1;
    var stateText = item.status === 'pending' ? '전달 중' : '전달됨';
    var label = '🤝 회의 ' + (item.turn_index || 1) + '/' + maxTurns + ' · ' +
      speaker.name + '에게 ' + stateText;
    var row = el('div', 'relay-row');
    var badge = el('span', 'relay-badge', label);
    badge.title = item.message || '';
    row.appendChild(badge);
    return row;
  }

  function updateTidyButtons() {
    dom.tidyButton.hidden = state.tidy;
    dom.restoreButton.hidden = !state.tidy;
  }

  // ── 보내기 ────────────────────────────────────────────────
  async function sendDesk(event) {
    event.preventDefault();
    if (state.sending || !state.session) return;
    var text = dom.deskInput.value.trim();
    if (!text) {
      dom.deskInput.focus();
      return;
    }
    state.sending = true;
    dom.deskSend.disabled = true;
    try {
      var data = await api('/api/muse-chat/send', {
        method: 'POST',
        body: {
          message: text,
          meeting_turns: 1,
          channel: 'desk',
          source: state.deskTarget === 'gemini' ? 'gemini'
            : (state.deskTarget === 'pickle' ? 'pickle' : 'web')
        }
      });
      if (data.item) {
        data.item._order = ++state.order;
        mergeItems(state.deskItems, [data.item], 'desk');
        renderDesk();
        updateDeskStatus();
      }
      dom.deskInput.value = '';
      dom.deskInput.focus();
      clearTimeout(state.deskTimer);
      if (state.activeTab === 'desk') {
        state.deskTimer = setTimeout(function () {
          syncDesk().then(function () {
            if (state.activeTab === 'desk' && state.session) startDeskPolling();
          });
        }, 4000);
      }
    } catch (error) {
      if (error.status !== 401) setStatus(dom.deskStatus, error.message, true);
      markGeminiMissing(error);
    } finally {
      state.sending = false;
      dom.deskSend.disabled = false;
    }
  }

  async function sendRoom(event) {
    event.preventDefault();
    if (state.sending || !state.session) return;
    var text = dom.roomInput.value.trim();
    if (!text) {
      dom.roomInput.focus();
      return;
    }
    var isMeeting = state.roomMode === 'meeting';
    var payload = {
      message: text,
      channel: 'room',
      meeting_turns: isMeeting ? state.roomTurns : 1
    };
    if (isMeeting) {
      payload.participants = meetingParticipants();
    } else {
      payload.source = state.askTarget === 'gemini' ? 'gemini' : 'web';
    }

    state.sending = true;
    dom.roomSend.disabled = true;
    try {
      var data = await api('/api/muse-chat/send', { method: 'POST', body: payload });
      if (data.item) {
        data.item._order = ++state.order;
        mergeItems(state.roomItems, [data.item], 'room');
        renderRoom(true);
      }
      dom.roomInput.value = '';
      dom.roomInput.focus();
      clearTimeout(state.roomTimer);
      if (state.activeTab === 'room') {
        state.roomTimer = setTimeout(function () {
          syncRoom(true).then(function () {
            if (state.activeTab === 'room' && state.session) startRoomPolling();
          });
        }, 4000);
      }
    } catch (error) {
      if (error.status !== 401) setStatus(dom.roomStatus, error.message, true);
      markGeminiMissing(error);
    } finally {
      state.sending = false;
      dom.roomSend.disabled = false;
    }
  }

  // ── 입력 환경설정 ─────────────────────────────────────────
  function meetingParticipants() {
    return JOIN_ORDER.filter(function (key) { return !!state.joins[key]; });
  }

  function applyRoomMode() {
    var isMeeting = state.roomMode === 'meeting';
    Array.prototype.slice.call(dom.roomModes.querySelectorAll('.mode')).forEach(function (button) {
      button.classList.toggle('is-active', button.getAttribute('data-mode') === state.roomMode);
    });
    dom.turnPills.hidden = !isMeeting;
    dom.joinRow.hidden = !isMeeting;
    dom.askRow.hidden = isMeeting;
    applyRoomPlaceholder();
  }

  function applyRoomPlaceholder() {
    if (state.roomMode === 'meeting') {
      dom.roomInput.placeholder = PLACEHOLDERS.meeting;
    } else {
      dom.roomInput.placeholder = state.askTarget === 'gemini'
        ? PLACEHOLDERS.geminiSingle
        : PLACEHOLDERS.single;
    }
  }

  function geminiOff(button, isGemini) {
    var off = isGemini && state.geminiConfigured === false;
    button.classList.toggle('is-off', off);
    button.title = off ? 'Gemini API 키가 아직 설정되지 않았어요 (Render 환경변수 GEMINI_API_KEY)' : '';
  }

  function applyJoins() {
    Array.prototype.slice.call(dom.joinPills.querySelectorAll('.join')).forEach(function (button) {
      var key = button.getAttribute('data-join');
      button.classList.toggle('is-active', !!state.joins[key]);
      geminiOff(button, key === 'gemini');
    });
  }

  function applyAskTarget() {
    Array.prototype.slice.call(dom.askTargets.querySelectorAll('.ask')).forEach(function (button) {
      var key = button.getAttribute('data-ask');
      button.classList.toggle('is-active', key === state.askTarget);
      geminiOff(button, key === 'gemini');
    });
    applyRoomPlaceholder();
  }

  function applyTurnPills() {
    Array.prototype.slice.call(dom.turnPills.querySelectorAll('.turn')).forEach(function (button) {
      button.classList.toggle('is-active', Number(button.getAttribute('data-turns')) === state.roomTurns);
    });
  }

  function applyDeskTarget() {
    Array.prototype.slice.call(dom.deskTargets.querySelectorAll('.target')).forEach(function (button) {
      var key = button.getAttribute('data-target');
      button.classList.toggle('is-active', key === state.deskTarget);
      geminiOff(button, key === 'gemini');
    });
    dom.deskInput.placeholder = DESK_PLACEHOLDERS[state.deskTarget] || DESK_PLACEHOLDERS.pickle;
  }

  // ── 이벤트 연결 ───────────────────────────────────────────
  function bindEvents() {
    dom.tabs.forEach(function (tab) {
      tab.addEventListener('click', function () { switchTab(tab.getAttribute('data-tab')); });
    });

    dom.logoutButton.addEventListener('click', signOut);
    if (dom.clearCache) dom.clearCache.addEventListener('click', tapClearCache);

    dom.deskTargets.addEventListener('click', function (event) {
      var button = event.target.closest('.target');
      if (!button) return;
      state.deskTarget = button.getAttribute('data-target');
      applyDeskTarget();
    });

    dom.joinPills.addEventListener('click', function (event) {
      var button = event.target.closest('.join');
      if (!button) return;
      var key = button.getAttribute('data-join');
      if (!key || !Object.prototype.hasOwnProperty.call(state.joins, key)) return;
      var next = !state.joins[key];
      if (!next && meetingParticipants().length <= 2) {
        setStatus(dom.roomStatus, '회의는 2명 이상이어야 해요', true);
        return;
      }
      state.joins[key] = next;
      writePref(JOIN_KEY, meetingParticipants().join(','));
      applyJoins();
    });

    dom.askTargets.addEventListener('click', function (event) {
      var button = event.target.closest('.ask');
      if (!button) return;
      state.askTarget = button.getAttribute('data-ask') === 'gemini' ? 'gemini' : 'muse';
      writePref(ASK_KEY, state.askTarget);
      applyAskTarget();
      dom.roomInput.focus();
    });

    dom.roomModes.addEventListener('click', function (event) {
      var button = event.target.closest('.mode');
      if (!button) return;
      state.roomMode = button.getAttribute('data-mode');
      writePref(MODE_KEY, state.roomMode);
      applyRoomMode();
      dom.roomInput.focus();
    });

    dom.turnPills.addEventListener('click', function (event) {
      var button = event.target.closest('.turn');
      if (!button) return;
      state.roomTurns = Number(button.getAttribute('data-turns')) || 4;
      writePref(TURNS_KEY, String(state.roomTurns));
      applyTurnPills();
    });

    dom.deskForm.addEventListener('submit', sendDesk);
    dom.roomForm.addEventListener('submit', sendRoom);

    dom.tidyButton.addEventListener('click', function () {
      state.tidy = true;
      renderRoom();
    });
    dom.restoreButton.addEventListener('click', function () {
      state.tidy = false;
      renderRoom();
    });

    [dom.deskInput, dom.roomInput].forEach(function (field) {
      field.addEventListener('keydown', function (event) {
        if (event.key !== 'Enter' || event.shiftKey || event.isComposing) return;
        if (!window.matchMedia('(pointer: fine)').matches) return;
        event.preventDefault();
        if (field === dom.deskInput) dom.deskForm.requestSubmit();
        else dom.roomForm.requestSubmit();
      });
      field.addEventListener('input', function () {
        field.style.height = 'auto';
        field.style.height = Math.min(field.scrollHeight, 150) + 'px';
      });
    });

    document.addEventListener('visibilitychange', function () {
      if (document.visibilityState !== 'visible' || !state.session) return;
      if (state.activeTab === 'desk') syncDesk();
      else syncRoom();
      loadHealth();
    });
  }

  // ── 화면 전체 내보내기 바 ────────────────────────────────
  function setupExport() {
    if (!window.OfficeExport) return;
    var deskBar = window.OfficeExport.panelBar({
      title: '비서실 지시',
      kicker: '비서실 지시',
      slug: 'AI비서실-비서실지시',
      getEntries: deskEntries
    });
    if (dom.tabDesk) dom.tabDesk.insertBefore(deskBar.el, dom.tabDesk.firstChild);
    dom.deskExport = deskBar;

    var roomBar = window.OfficeExport.panelBar({
      title: '에이전트 채팅방',
      kicker: '에이전트 채팅방',
      slug: 'AI비서실-에이전트채팅방',
      getEntries: roomEntries
    });
    if (dom.tabRoom) dom.tabRoom.insertBefore(roomBar.el, dom.tabRoom.firstChild);
    dom.roomExport = roomBar;
  }

  // ── 시작 ──────────────────────────────────────────────────
  function init() {
    bindEvents();
    setupExport();
    state.roomMode = readPref(MODE_KEY, 'single') === 'meeting' ? 'meeting' : 'single';
    var storedTurns = Number(readPref(TURNS_KEY, '4'));
    state.roomTurns = [4, 6, 8].indexOf(storedTurns) >= 0 ? storedTurns : 4;
    state.askTarget = readPref(ASK_KEY, 'muse') === 'gemini' ? 'gemini' : 'muse';
    var storedJoins = String(readPref(JOIN_KEY, '') || '');
    if (storedJoins) {
      var picked = storedJoins.split(',');
      state.joins = { 'agent-room': false, pickle: false, gemini: false };
      JOIN_ORDER.forEach(function (key) {
        if (picked.indexOf(key) >= 0) state.joins[key] = true;
      });
      if (meetingParticipants().length < 2) {
        state.joins = { 'agent-room': true, pickle: true, gemini: false };
      }
    }
    writePref(TURNS_KEY, String(state.roomTurns));
    applyRoomMode();
    applyTurnPills();
    applyDeskTarget();
    applyJoins();
    applyAskTarget();

    var session = readSession();
    if (session) {
      state.session = session;
      enterApp();
    } else {
      showLogin('');
    }
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init);
  } else {
    init();
  }
})();
