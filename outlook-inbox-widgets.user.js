// ==UserScript==
// @name         Outlook Inbox Widgets
// @namespace    https://github.com/erinschief/outlook-web-styler
// @version      0.4.25
// @description  Collapsible personal-inbox widgets for unread mail, today's schedule, focus sessions, and Self/Waiting categories.
// @author       Erin
// @icon         data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAGAAAABgCAYAAADimHc4AAAACXBIWXMAAAsTAAALEwEAmpwYAAAG4klEQVR4nO2dW4wURRSGDyreQNQQjfGWKKAxMRGviS8mJohoolG8RhIfffVJfRBlE0F5lIiY3amaXXYTCWs2UTRqAGOiDyYGkCjhsu7OqR5RXPCCLCASsc05vTO4Y0/T3VXd1bcvqRdmtqbr/HU5dep0AVBRUVFRUVFRUVFRUVFRUREF0bgRhPMSSNwKQu0BgUdBKreQReDRqTZuAalehL7xGywa3rkDBH5m3SjSdsGtUHNuT8/wK9xzQOJbIPAf+41X2ShkC4Fr2DaJ0o+XVL1eBQmxhW2UYM/far2RMgciJDISaNqx3TiZl4JvmjU+LTJBc75QEyDUcujHhTB4YBYUlcEDs0DgrdxWoQ4GCHCKv2eMoKlH4Hsg9lwEZWNodA5INRIgwmZzfn6Q8V13BpSVFe5ZgSLUxxbo/whvsrpNOyXs+Z30jl/cdToS6gXQxtv1+VW+XL/ygiDVq8lNQ1Lt86+8cYuJZy8EtOD6T0N79SuXOOlb+dqJ2SaevRDQVOw/Aib1K++2wFSkZKdKgIwKINRK9oXLztDoHLZF6gJ4c9yv7Kb24/lQNnq3zQTpPAdS/Rxoo2QFaI+GJj/MsHs2FB3XnQHCeQIEjoWyjTZhfuT0iNjFD1dUpLMIBG6PZJN0BbB1SpQwonkzCPwwli3sCDB1SiRxGGrN+ZBXesevBYG9HN2Mawdt4v7w6XKSG9GPV0BeWL9/LkhcDVKd0G6/Nl0rp/lQ7YwwIo5yo7Lsug5SvJ+Dj4cjGHk3r3upC9AKx/KPYyPC+nCIG7lm9DzICnzcSi4l/hShQ+2f5vlZEaDF8K5z+WECT4k6G6AQpPOs9fOEmvNQ94Cjbwf6jTvQcPOCafVYFaDFOudSnmYEHo/Qk74GgfdC2gi8GwR+GaHD/OUtyKOX+daXCQFa9P1wNT+swL8jpnQshKSp4U3snYXv8af4+33qusB6MyWAbmOlcz2YJulOkUkBpg/3LyIP98Gxy7WfP61pMdMCtOtyFoHE78KPCHUEJPb8b8ELAzkGwnmeF83wv7ePvbo4jkEuBNB1+VaEyDhrucbsZUV0jUm0uORGgBa9P14YedPDqeEBwT6bm8PcCaC37f8KROOedh218btAqs+thkdyK0CLAWceSLUhdNq79z1KihqJ+Dcb+LdMk3sBTIR+bYbICyOAzuGHzUOiwgnQ9mjUsmjBvrbhG/y3VEcadJsGcy1A1ANwm4kC5BTQaCukANMTYVeCxGM+hj/Gn9F3wkLZfXV8cGqnTOvO3qmN20mvUORT7QGJm0CoN0DiA4EZgRwVxpdBqD+LKUAL4VwJQq3j3s5Fvc3/Fgba5ZIhvRhV9BMvMq7AjVDDJV13zPXmne2NZiEFiIuXTvKt/sLeFmMn1HBpQPBvO2hTBAHqYwuSfcEQN/smH9BuH8ougFCPRTzjjVuOQA2fMd+AvArg8lzfk4LhO0fDarPHrHkUwCXjq3fSN357bVhnToQ8CiDIZbRk/NMj4bVyClBvPGXf+O2RsKxcAtTZ25nMkAB/6Ede8ySANOFq4kcw0LzK8+PVxwZE+LQcAkj1uJFeS4ZvUf/+GjOjAR8ttgAuvTRhaIfbiZmpaGd8r4gzE/wqzdBb8pJiOyZ6akICUKk37o/ZuC55k2lksYUlUvKXJQHoKNToVQVSvQLZeUn6ROYFoMSwWLEhuh3Qf147mIlcf2lw+gklgIaXJBqLozeQrmbsXulIakd+3fBSWtITQMdLEup1MDwNeSJEOYUyjTCcQdGJ0SkKP4jXyLq6LfhFNTzEV7bQ99K+xENGebnCsgB0vBkbuhfTZEPjlvX753Y81y+5EYA6amzoXSgTW3PdMtyRQEup7LkRQJ0AAxe3Bq0HyZfebTP1BDiDF5NpAQhKEefpSOPlZZ0y1OH6Rp2CzuTFZHYK8r2mCzenLkBfx7tanMsT4e91DawlgNoNicTg6XZAEsNLYko2Hi/+k5bOBsBNuRFAqPehcIiIx492R8AqKBwyYijCpgA15z4oHGsnZk/LxcysAHjMTKJWFhG4MfMCCPUuFJYaLsm+AHEioXnB5SPJcG/T2BBAqG+sX0qSODVcamQjpvu5rwDOw1AKZIiNIYUfyIie8T4x/rnf90tDrTm/axKBnXI4kYtHMo10nsyA4b2SSLp6HhABVwmnVrAHSotLXhG9Q2bJ+ALX2jZBNhBd/vuVZHv+atvNzp57KtTvKRj/CAh82nZzs8mAM4+zlBObcsg1PcOdchVAMaNHeFdqzvg7yrPJMrlAU6KsdzXO8RgL7HEOrFFsp/DhhaThW7saizljjU6r6MiQ75qgSwPpsJ/fwt899dkqjucXNqRcUVFRUQEp8y+HrrdrbFozEgAAAABJRU5ErkJggg==
// @match        https://outlook.office.com/*
// @match        https://outlook.office365.com/*
// @match        https://outlook.live.com/*
// @match        https://outlook.cloud.microsoft/*
// @updateURL    https://raw.githubusercontent.com/erinschief/outlook-web-styler/main/outlook-inbox-widgets.user.js
// @downloadURL  https://raw.githubusercontent.com/erinschief/outlook-web-styler/main/outlook-inbox-widgets.user.js
// @run-at       document-idle
// @grant        GM_addStyle
// @grant        GM_getValue
// @grant        GM_setValue
// ==/UserScript==

(() => {
  'use strict';

  const ROOT_ID = 'erin-inbox-widgets';
  const STORE = 'erinInboxWidgets.v1';
  const cache = new Map();
  const defaultState = () => ({
    collapsed: false,
    tab: 'timeline',
    todo: 'self',
    selfOrder: [],
    selfSort: 'custom',
    titleEdits: {},
    allDayExpanded: false,
    scheduleDate: '',
    schedule: [],
    localBlocks: []
  });
  let state = defaultState();
  let storageKey = '';
  let sessionKey = '';
  try {
    sessionKey = sessionStorage.getItem('erinWidgetsSession') || `${Date.now()}-${Math.random().toString(36).slice(2)}`;
    sessionStorage.setItem('erinWidgetsSession', sessionKey);
  } catch (_) { sessionKey = `${Date.now()}-${Math.random().toString(36).slice(2)}`; }
  let accountId = '';
  let saveTimer = 0;
  let renderPending = false;
  let activeDrag = null;
  let scanTimer = 0;
  let scanGeneration = 0;
  let lastUserScroll = 0;
  let observedScroller = null;
  let scanTarget = null;
  let scanGroup = '';
  let scanGroupOrder = [];
  let geometryFrame = 0;
  let themeDirty = true;
  let lastMinute = '';
  let lastDayKey = '';
  let lastPanelHtml = null;
  let lastMountAt = 0;
  const categoryStyleCache = new WeakMap();
  let lastVisibleScrollHeight = -1;
  let root = null;
  let renderTimer = 0;
  let summaryTimer = 0;
  let observer = null;
  let focusTick = 0;
  let scanning = false;
  let scanComplete = false;
  let scanProgress = 0;
  let scannedScroller = null;
  let initialRefreshQueued = false;
  let initialRefreshDone = false;
  let scheduleRefreshGeneration = 0;
  let scheduleRefreshOpenedMyDay = false;
  let lastInboxCounts = null;
  let countCacheSnapshot = null;
  let lastUnreadById = null;
  let lastVisibleIds = [];
  let lastVisibleScrollTop = -1;
  let pendingBlock = null;
  let focus = { part: 0, elapsed: 0, running: false, finished: false, last: 0 };
  const PARTS = [
    ['focus', 25, 'Focus 1 of 2'],
    ['break', 5, 'Rest'],
    ['focus', 25, 'Focus 2 of 2'],
    ['break', 20, 'Break']
  ];
  const ICONS = {
    meeting: '<circle cx="6" cy="5" r="2.3"/><path d="M1.8 13c0-2.5 2-4 4.2-4s4.2 1.5 4.2 4"/><circle cx="11.5" cy="5.8" r="1.8"/><path d="M12 9.2c1.6.2 2.8 1.4 2.8 3.3"/>',
    focus: '<circle cx="8" cy="8" r="5.5"/><circle cx="8" cy="8" r="2"/>',
    admin: '<rect x="2.5" y="2.5" width="11" height="11" rx="2"/><path d="M5.5 8.2l1.8 1.8 3.2-3.8"/>',
    break: '<path d="M3 6h8v3.5a3 3 0 0 1-3 3H6a3 3 0 0 1-3-3z"/><path d="M11 7h1.3a1.7 1.7 0 0 1 0 3.4H11"/>'
  };
  const icon = kind => `<svg class="eiw-kind-icon" viewBox="0 0 16 16" aria-hidden="true">${ICONS[kind] || ICONS.meeting}</svg>`;
  function reorderIds(ids, from, to) {
    const reordered = ids.slice(), oldIndex = reordered.indexOf(from), newIndex = reordered.indexOf(to);
    if (oldIndex < 0 || newIndex < 0 || oldIndex === newIndex) return reordered;
    reordered.splice(newIndex, 0, reordered.splice(oldIndex, 1)[0]);
    return reordered;
  }

  const esc = value => String(value ?? '').replace(/[&<>"']/g, c => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
  })[c]);
  const decodeEntities = value => value.replace(/&(amp|lt|gt|quot|#39|#x[0-9a-f]+|#\d+);/gi, (_, entity) => {
    const named = { amp: '&', lt: '<', gt: '>', quot: '"', '#39': "'" };
    if (named[entity.toLowerCase()] !== undefined) return named[entity.toLowerCase()];
    const hex = entity[0] === '#' && entity[1]?.toLowerCase() === 'x';
    return String.fromCodePoint(parseInt(entity.slice(hex ? 2 : 1), hex ? 16 : 10));
  });

  // Outlook intercepts both innerHTML and DOMParser inside extension userscripts. Tokenize only our
  // controlled templates and construct the live tree exclusively through DOM creation methods.
  function setMarkup(host, html) {
    const fragment = document.createDocumentFragment();
    const stack = [fragment];
    const voidElements = new Set(['br', 'hr', 'img', 'input', 'meta', 'link']);
    const tokens = html.matchAll(/<\/(?:[a-z][\w-]*)\s*>|<[a-z][\w-]*(?:\s+[^>]*)?\/?>|[^<]+/gi);
    for (const token of tokens) {
      const source = token[0];
      if (source.startsWith('</')) {
        if (stack.length > 1) stack.pop();
        continue;
      }
      if (!source.startsWith('<')) {
        stack[stack.length - 1].appendChild(document.createTextNode(decodeEntities(source)));
        continue;
      }
      const opening = source.match(/^<([a-z][\w-]*)([\s\S]*?)\/?\s*>$/i);
      if (!opening) continue;
      const tag = opening[1].toLowerCase();
      const parent = stack[stack.length - 1];
      const svg = tag === 'svg' || parent.namespaceURI === 'http://www.w3.org/2000/svg';
      const element = svg ? document.createElementNS('http://www.w3.org/2000/svg', tag) : document.createElement(tag);
      for (const attribute of opening[2].matchAll(/([:@\w-]+)(?:\s*=\s*"([^"]*)")?/g)) {
        element.setAttribute(attribute[1], decodeEntities(attribute[2] ?? ''));
      }
      parent.appendChild(element);
      if (!voidElements.has(tag) && !/\/\s*>$/.test(source)) stack.push(element);
    }
    host.replaceChildren(fragment);
  }
  const dateKey = date => `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}-${String(date.getDate()).padStart(2, '0')}`;
  const todayKey = () => dateKey(new Date());
  function normalizeState(value) {
    const next = Object.assign(defaultState(), value && typeof value === 'object' ? value : {});
    if (!['timeline', 'schedule', 'focus', 'todo'].includes(next.tab)) next.tab = 'timeline';
    if (!['self', 'waiting'].includes(next.todo)) next.todo = 'self';
    if (!['custom', 'recent'].includes(next.selfSort)) next.selfSort = 'custom';
    for (const key of ['selfOrder', 'schedule', 'localBlocks']) if (!Array.isArray(next[key])) next[key] = [];
    if (!next.idLastSeen || typeof next.idLastSeen !== 'object' || Array.isArray(next.idLastSeen)) next.idLastSeen = {};
    if (!next.titleEdits || typeof next.titleEdits !== 'object' || Array.isArray(next.titleEdits)) next.titleEdits = {};
    next.localBlocks = next.localBlocks.filter(x => x && /^\d{4}-\d{2}-\d{2}$/.test(x.date) && x.date >= todayKey() && Number.isFinite(x.start) && Number.isFinite(x.end));
    return next;
  }
  function readAccount() {
    // Only inspect the account control: message senders must never select the storage account.
    const control = document.querySelector('#mectrl_currentAccount_secondary') || document.querySelector('#owa-me-control-container, #mectrl_main_body, #mectrl_headerPicture');
    const text = control ? [control.textContent, control.getAttribute('aria-label'), control.getAttribute('title'),
      ...[...control.querySelectorAll('[title], [aria-label], [data-email]')].flatMap(el => [el.title, el.getAttribute('aria-label'), el.getAttribute('data-email')])].join(' ') : '';
    return text.match(/[A-Z0-9.!#$%&'*+/=?^_`{|}~-]+@[A-Z0-9.-]+\.[A-Z]{2,}/i)?.[0].toLowerCase() || '';
  }
  function syncAccount() {
    const id = readAccount();
    // Until identified, persist only within this tab's session, never a host-wide shared bucket.
    if (storageKey && (!id || id === accountId)) return;
    flushSave();
    const previous = accountId;
    state.focus = { ...focus };
    accountId = id;
    storageKey = id ? `${STORE}:${location.host}:${id}` : `${STORE}:${location.host}:session:${sessionKey}`;
    let saved = GM_getValue(storageKey, null);
    if (!saved && !GM_getValue(`${STORE}:migrated`, false)) {
      saved = GM_getValue(STORE, null);
      if (saved) GM_setValue(`${STORE}:migrated`, true);
    }
    // Keep this tab's unsaved session preferences when the account control appears late.
    state = normalizeState(saved || (!previous ? state : null));
    const storedFocus = state.focus;
    focus = storedFocus && Number.isInteger(storedFocus.part) && storedFocus.part >= 0 && storedFocus.part < PARTS.length
      ? { part: storedFocus.part, elapsed: Math.max(0, Number(storedFocus.elapsed) || 0), running: !!storedFocus.running, finished: !!storedFocus.finished, last: Number(storedFocus.last) || Date.now() }
      : { part: 0, elapsed: 0, running: false, finished: false, last: 0 };
    activeDrag?.(); pendingBlock = null; renderPending = false; resizeObserver?.disconnect();
    scanGeneration++;
    cache.clear(); scannedScroller = null; scanComplete = false; scanGroup = ''; scanGroupOrder = [];
    lastInboxCounts = null; countCacheSnapshot = null;
    if (typeof lastUnreadById !== 'undefined') lastUnreadById = null;
    if (typeof lastVisibleIds !== 'undefined') { lastVisibleIds = []; lastVisibleScrollTop = -1; lastVisibleScrollHeight = -1; }
    if (typeof lastPanelHtml !== 'undefined') lastPanelHtml = null;
    initialRefreshQueued = false; initialRefreshDone = false;
    scheduleRefreshGeneration++; scheduleRefreshOpenedMyDay = false;
    if (root) { root.remove(); root = null; }
    if (focus.running) startFocus(true);
    else clearInterval(focusTick);
    save();
  }
  function flushSave() {
    clearTimeout(saveTimer); saveTimer = 0;
    if (!storageKey) return;
    state.focus = { ...focus };
    GM_setValue(storageKey, state);
  }
  function save() {
    clearTimeout(saveTimer);
    saveTimer = setTimeout(flushSave, 180);
  }
  function pruneState() {
    state.localBlocks = state.localBlocks.filter(x => x.date >= todayKey());
    // Keep a bounded history of title/order customizations. A native inbox filter is not
    // evidence that an off-screen message was deleted, so retain absent IDs until aged out.
    state.idLastSeen ||= {};
    const today = todayKey(), cutoff = new Date(); cutoff.setDate(cutoff.getDate() - 90);
    for (const id of cache.keys()) state.idLastSeen[id] = today;
    const expired = id => {
      if (!state.idLastSeen[id]) { state.idLastSeen[id] = today; return false; }
      return state.idLastSeen[id] < dateKey(cutoff);
    };
    state.selfOrder = state.selfOrder.filter(id => !expired(id));
    for (const id of Object.keys(state.titleEdits)) if (expired(id)) delete state.titleEdits[id];
    for (const id of Object.keys(state.idLastSeen)) if (state.idLastSeen[id] < dateKey(cutoff)) delete state.idLastSeen[id];
    save();
  }
  const interactionActive = () => !!activeDrag || !!root?.contains(document.activeElement) &&
    !!document.activeElement?.matches('input, [contenteditable="true"]');
  const personalInbox = () => /^\/mail(?:\/?$|\/inbox\/?$)/i.test(location.pathname);
  const searchActive = () => document.documentElement.dataset.erinSearch === 'open' ||
    !!document.querySelector('button[aria-label="Exit search"]') || /\/search(?:\/|$)/i.test(location.pathname);
  const widgetContext = () => personalInbox() && !searchActive();
  const dataLoadingAllowed = () => widgetContext() && !state.collapsed;
  function inboxFolderCounts() {
    const folders = [...document.querySelectorAll('[role="treeitem"][title], [role="treeitem"][aria-label]')].map(el => {
      const text = el.getAttribute('title') || el.getAttribute('aria-label') || '';
      const full = text.match(/^Inbox\s*[-–—]\s*([\d,]+)\s+items?(?:\s*\(([\d,]+)\s+unread\))?\s*$/i);
      if (full) return { el, total: Number(full[1].replaceAll(',', '')), unread: Number((full[2] || '0').replaceAll(',', '')) };
      const unreadOnly = text.match(/^Inbox\b[^0-9]*\(?([\d,]+)\s+unread\)?/i);
      if (unreadOnly) return { el, total: null, unread: Number(unreadOnly[1].replaceAll(',', '')) };
      return null;
    }).filter(Boolean);
    const selected = folders.find(folder => folder.el.getAttribute('aria-selected') === 'true');
    // Favorites can duplicate the personal Inbox. If unselected Inboxes disagree, do not
    // accidentally report a shared mailbox's totals as the personal Inbox.
    const folder = selected || (folders.every(x => x.total === folders[0].total && x.unread === folders[0].unread) ? folders[0] : null);
    return folder ? { total: folder.total, unread: folder.unread } : null;
  }
  const visible = el => !!el && el.getClientRects().length > 0;
  const messageList = () => {
    const lists = [...document.querySelectorAll('[data-app-section="MessageList"]')];
    if (lists.length <= 1) return lists[0] || null;
    return lists.find(list => visible(list) && list.querySelector('[role="complementary"], [role="listbox"]')) ||
      lists.find(visible) || lists[0] || null;
  };

  GM_addStyle(`
    #${ROOT_ID}{--bg:var(--colorNeutralBackground1,#fff);--ink:var(--colorNeutralForeground1,#242424);--mute:var(--colorNeutralForeground3,#616161);--line:var(--colorNeutralStroke2,#e0e0e0);--brand:var(--colorBrandBackground,#0f6cbd);--red:#d13438;--orange:#e8820c;--purple:#8764b8;--blue:#4aa3f0;--green:#2e8b6e;--meet:#d6e8f8;--focus:#d5efe4;--admin:#f6e8c8;--rest:#e8e9ec;flex:0 0 auto;width:100%;box-sizing:border-box;padding:0 8px 8px;color:var(--ink);font:13px/1.35 "Segoe UI Variable","Segoe UI",sans-serif;container-type:inline-size;z-index:3}
    @media(prefers-color-scheme:dark){#${ROOT_ID}{--bg:var(--colorNeutralBackground1,#1f2226);--ink:var(--colorNeutralForeground1,#e8eaed);--mute:var(--colorNeutralForeground3,#9aa1ab);--line:var(--colorNeutralStroke2,#3a3d42);--meet:#1c3a57;--focus:#173d31;--admin:#47381a;--rest:#2b2e34}}
    #${ROOT_ID} *{box-sizing:border-box}#${ROOT_ID} button,#${ROOT_ID} input{font:inherit;color:inherit}
    #${ROOT_ID} button{cursor:pointer}#${ROOT_ID} button:focus-visible,#${ROOT_ID} [tabindex]:focus-visible{outline:2px solid var(--brand);outline-offset:1px}
    .eiw-shell{background:var(--bg);border:1px solid var(--line);border-radius:10px;box-shadow:0 3px 16px rgba(0,0,0,.10);overflow:hidden}
    .eiw-top{height:38px;display:flex;align-items:center;gap:6px;padding:4px 6px 4px 10px}.eiw-title{font-weight:650;flex:1;white-space:nowrap}.eiw-summary{color:var(--mute);font-size:11px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
    .eiw-iconbtn,.eiw-tab,.eiw-btn{border:1px solid transparent;background:transparent;border-radius:6px;min-height:28px}.eiw-iconbtn{width:30px;padding:0;font-size:17px;display:grid;place-items:center;line-height:1}.eiw-iconbtn:hover,.eiw-btn:hover{background:color-mix(in srgb,var(--brand) 9%,transparent)}
    .eiw-tabs{display:grid;grid-template-columns:repeat(4,1fr);gap:3px;padding:0 6px 6px}.eiw-tab{padding:4px 5px;color:var(--mute);white-space:nowrap;overflow:hidden;text-overflow:ellipsis}.eiw-tab[aria-selected="true"]{background:var(--brand);color:#fff}.eiw-panel{border-top:1px solid var(--line);padding:10px;max-height:min(480px,55vh);overflow:auto}.eiw-empty{color:var(--mute);padding:18px 8px;text-align:center}.eiw-note{font-size:11px;color:var(--mute);margin:0 0 8px}.eiw-hd{display:flex;align-items:center;justify-content:space-between;gap:8px;margin-bottom:7px}.eiw-hd b{font-size:13px}.eiw-btn{border-color:var(--line);padding:4px 9px;background:var(--bg)}
    .eiw-timeline{position:relative;height:106px;padding-top:20px}.eiw-line{position:relative;display:flex;height:58px}.eiw-line:before{content:"";position:absolute;left:0;right:0;top:31px;border-top:2px solid #9aa1ab}.eiw-bucket{position:relative;min-width:36px}.eiw-bucket+.eiw-bucket:before{content:"";position:absolute;left:0;top:22px;height:20px;border-left:2px solid #9aa1ab}.eiw-bname{position:absolute;left:6px;top:0;font-size:9px;white-space:nowrap;transform:rotate(-28deg);transform-origin:left bottom}.eiw-bcount{position:absolute;left:5px;top:42px;font-size:9px;color:var(--mute)}.eiw-dot{position:absolute;top:28px;width:7px;height:7px;margin:-1px 0 0 -3px;border-radius:50%;background:var(--brand)}.eiw-dot.read{width:1px;height:9px;margin:0;border-radius:1px;background:var(--mute);opacity:.34}.eiw-dot.newest{width:11px;height:11px;margin:-3px 0 0 -5px;box-shadow:0 0 0 3px color-mix(in srgb,var(--brand) 28%,transparent)}.eiw-dot.oldest{width:11px;height:11px;margin:-3px 0 0 -5px;background:var(--red)}.eiw-total{position:absolute;right:0;top:0;color:var(--mute);font-size:10px}.eiw-total b{font-size:14px;color:var(--brand)}.eiw-ends{display:flex;justify-content:space-between;font-size:10px;line-height:1.2;padding-top:5px}.eiw-ends span:first-child{color:var(--brand)}.eiw-ends span:last-child{text-align:right;color:var(--red)}
    .eiw-day{display:flex;gap:6px;align-items:center;overflow-x:auto;padding:5px 0}.eiw-pill{flex:none;border-left:4px solid var(--blue);background:color-mix(in srgb,var(--blue) 12%,var(--bg));border-radius:6px;padding:5px 8px;max-width:220px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}.eiw-strip{position:relative;height:56px;border-top:1px solid var(--line);margin:18px 0 8px}.eiw-hour{position:absolute;top:-16px;bottom:0;border-left:1px solid var(--line);font-size:9px;color:var(--mute);padding-left:2px}.eiw-event{position:absolute;top:7px;height:40px;min-width:2px;border-left:4px solid var(--brand);border-radius:5px;background:var(--meet);padding:4px 6px;overflow:hidden;white-space:nowrap;text-overflow:ellipsis;font-size:10px}.eiw-event.focus{background:var(--focus);border-color:var(--green)}.eiw-event.admin{background:var(--admin);border-color:#b07d12}.eiw-event.break{background:var(--rest);border-color:#7b8190}.eiw-now{position:absolute;top:-5px;bottom:0;border-left:2px solid var(--red)}.eiw-now:before{content:"Now";position:absolute;top:-13px;left:-10px;background:var(--red);color:#fff;font-size:8px;padding:0 3px;border-radius:2px}.eiw-next{font-size:11px;font-weight:650;color:var(--red);min-height:15px}.eiw-local{font-size:10px;color:var(--mute);margin-top:8px}.eiw-local-list{display:flex;gap:5px;overflow-x:auto}.eiw-local-list button{flex:none;border:1px dashed var(--brand);background:transparent;border-radius:5px;padding:4px 7px}
    .eiw-focus{position:relative;display:flex;gap:14px;align-items:center}.eiw-ring{position:relative;width:118px;height:118px;flex:none}.eiw-ring svg{width:100%;height:100%;transform:rotate(-90deg)}.eiw-ring circle{fill:none;stroke-width:9}.eiw-ring .back{stroke:var(--line)}.eiw-ring .fill{stroke:var(--green);stroke-linecap:round;stroke-dasharray:314;transition:stroke-dashoffset .2s linear}.eiw-clock{position:absolute;inset:0;display:grid;place-content:center;text-align:center}.eiw-clock b{font-size:25px;font-variant-numeric:tabular-nums}.eiw-clock span{font-size:10px;color:var(--mute)}.eiw-focus-side{flex:1;min-width:0}.eiw-parts{display:flex;gap:3px;height:42px;margin-bottom:10px}.eiw-part{display:grid;place-items:center;min-width:25px;border-radius:5px;background:var(--focus);color:var(--green);font-size:9px;opacity:.65}.eiw-part.break{background:var(--rest);color:var(--mute)}.eiw-part.current{outline:2px solid var(--brand);opacity:1}.eiw-controls{display:flex;gap:5px;flex-wrap:wrap}.eiw-finish{position:absolute;inset:-2px;background:var(--bg);display:grid;place-content:center;text-align:center;border-radius:8px;z-index:2}.eiw-finish b{font-size:18px}.eiw-finish p{color:var(--mute);margin:4px 0 8px}
    .eiw-switch{display:flex;gap:3px}.eiw-switch button{border:1px solid var(--line);background:var(--bg);padding:3px 9px;border-radius:999px}.eiw-switch button[aria-pressed="true"]{background:var(--brand);border-color:var(--brand);color:#fff}.eiw-cards{display:flex;flex-direction:column;gap:7px}.eiw-card{position:relative;height:76px;min-height:76px;display:flex;gap:7px;align-items:flex-start;border:1px solid var(--line);border-left:4px solid var(--orange);border-radius:8px;background:var(--bg);padding:8px 8px 8px 10px;overflow:hidden}.eiw-card.waiting{border-left-color:var(--purple)}.eiw-card.overdue{border-left-color:var(--red);background:color-mix(in srgb,var(--red) 5%,var(--bg))}.eiw-card.dragging{opacity:.55}.eiw-card-main{flex:1;min-width:0}.eiw-card-title,.eiw-people,.eiw-tags{height:18px;line-height:18px;white-space:nowrap;overflow-x:auto;overflow-y:hidden;scrollbar-width:none;text-overflow:ellipsis}.eiw-card-title{font-size:13px;font-weight:650}.eiw-people{font-size:11px;color:var(--mute)}.eiw-tags{display:flex;gap:5px}.eiw-tag{flex:none;border-radius:999px;padding:0 7px;background:color-mix(in srgb,var(--orange) 18%,var(--bg));color:color-mix(in srgb,var(--orange) 75%,var(--ink));font-size:10px;font-weight:600}.eiw-card.waiting .eiw-tag.main{background:color-mix(in srgb,var(--purple) 18%,var(--bg));color:color-mix(in srgb,var(--purple) 75%,var(--ink))}.eiw-tag.extra{background:color-mix(in srgb,var(--blue) 14%,var(--bg));color:color-mix(in srgb,var(--blue) 75%,var(--ink))}.eiw-age{width:42px;flex:none;text-align:center}.eiw-age b{display:block;font-size:15px}.eiw-age span{font-size:9px;color:var(--mute)}.eiw-open{align-self:center;width:28px;height:28px;border:1px solid transparent;background:transparent;border-radius:6px}.eiw-open:hover{border-color:var(--line);color:var(--brand)}.eiw-more{width:100%;margin-top:7px}
    #${ROOT_ID}[data-collapsed="true"] .eiw-tabs,#${ROOT_ID}[data-collapsed="true"] .eiw-panel,#${ROOT_ID}[data-collapsed="true"] .eiw-summary,#${ROOT_ID}[data-collapsed="true"] .eiw-refresh{display:none}
    #${ROOT_ID}[data-collapsed="true"] .eiw-title{flex:1}
    [data-testid="virtuoso-scroller"][data-erin-inbox-scan]{position:relative!important;pointer-events:none!important}
    [data-testid="virtuoso-scroller"][data-erin-inbox-scan]>*{visibility:hidden!important}
    [data-testid="virtuoso-scroller"][data-erin-inbox-scan]:after{content:"Refreshing widget data…";visibility:visible!important;position:sticky;left:0;top:42%;width:100%;height:44px;display:grid;place-items:center;color:var(--colorNeutralForeground3,#616161);font:13px/1.35 "Segoe UI Variable","Segoe UI",sans-serif}
    @container(max-width:519px){.eiw-bname,.eiw-bcount{display:none}.eiw-line{height:48px}.eiw-line:before{top:23px}.eiw-dot{top:20px}.eiw-ends{margin-top:-6px}.eiw-focus{align-items:flex-start}.eiw-ring{width:96px;height:96px}.eiw-clock b{font-size:20px}.eiw-tab{font-size:11px}.eiw-event{padding:4px 2px}.eiw-summary{max-width:90px}}
    @media(prefers-reduced-motion:reduce){#${ROOT_ID} *{scroll-behavior:auto!important;transition:none!important}}
  `);

  GM_addStyle(`
    #${ROOT_ID}{padding:0 0 8px;--on-brand:#fff;--oldest-unread:color-mix(in srgb,var(--brand) 72%,#000);min-width:0}
    #${ROOT_ID} .eiw-shell{width:calc(100% - 2px);min-width:0;margin-inline:1px}
    #${ROOT_ID} .eiw-top{height:44px;gap:8px;padding:5px 7px 5px 12px}
    #${ROOT_ID} .eiw-title{flex:0 0 auto;font-size:14px}
    #${ROOT_ID} .eiw-summary{flex:1;min-width:0;overflow:visible;text-overflow:clip;font-size:13px;line-height:1.1}
    #${ROOT_ID} .eiw-summary b{font-size:18px;color:var(--brand);font-weight:750}#${ROOT_ID} .eiw-summary b.eiw-inbox-total{color:var(--mute)}
    #${ROOT_ID} .eiw-tab[aria-selected="true"],#${ROOT_ID} .eiw-switch button[aria-pressed="true"]{color:var(--on-brand)!important}
    #${ROOT_ID} .eiw-refresh{color:var(--ink)}#${ROOT_ID} .eiw-refresh svg{width:17px;height:17px;fill:none;stroke:currentColor;stroke-width:1.45;stroke-linecap:round;stroke-linejoin:round}
    #${ROOT_ID} .eiw-collapse{position:relative;font-size:0;padding:0}
    #${ROOT_ID} .eiw-collapse:after{content:"";display:block;width:18px;height:18px;background:currentColor;mask:url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 16 16'%3E%3Cpath d='M3 5.5 8 10.5l5-5' fill='none' stroke='black' stroke-width='1.8' stroke-linecap='round' stroke-linejoin='round'/%3E%3C/svg%3E") center/contain no-repeat;transition:transform .18s ease}
    #${ROOT_ID}[data-collapsed="true"] .eiw-collapse:after{transform:rotate(180deg)}
    #${ROOT_ID} .eiw-panel{overflow:hidden;padding:10px 12px 12px}
    #${ROOT_ID} .eiw-bname,#${ROOT_ID} .eiw-oldest-bound{color:var(--mute)!important}
    #${ROOT_ID} .eiw-timeline{height:103px;padding:12px 6px 0}.eiw-total{display:none}.eiw-bcount{display:block!important;left:50%;top:42px;transform:translateX(-50%);font-size:9px;white-space:nowrap}.eiw-bcount b{color:var(--brand)}#${ROOT_ID} .eiw-line{--axis-y:31px;--end-cap-rise:9px;--end-label-gap:10px;height:54px;z-index:1}#${ROOT_ID} .eiw-line:before{top:var(--axis-y)}#${ROOT_ID} .eiw-line:after{content:"";position:absolute;right:0;top:calc(var(--axis-y) - var(--end-cap-rise));height:20px;border-left:2px solid #9aa1ab}.eiw-oldest-bound{position:absolute;left:100%;right:auto;top:auto;bottom:calc(100% - var(--axis-y) + var(--end-cap-rise) + var(--end-label-gap));width:max-content;height:auto;writing-mode:horizontal-tb;transform:rotate(-90deg);transform-origin:left bottom;font-family:inherit;font-size:9px;line-height:9px;font-weight:400;letter-spacing:normal;white-space:nowrap;z-index:2}.eiw-dot{top:var(--axis-y)!important;margin:0!important;transform:translate(-50%,-50%);width:8px;height:8px}.eiw-dot.read{width:1px;height:9px;margin:0!important;border-radius:1px;background:var(--mute);opacity:.34}.eiw-dot.newest,.eiw-dot.oldest{width:11px;height:11px;margin:0!important}.eiw-dot.oldest{background:var(--oldest-unread)}#${ROOT_ID} .eiw-ends{position:relative;z-index:2}#${ROOT_ID} .eiw-ends span:last-child{color:var(--oldest-unread)}.eiw-oldest-link{position:absolute;inset:0;width:100%;height:100%;overflow:visible;pointer-events:none;z-index:0;color:var(--oldest-unread)}.eiw-oldest-link path{fill:none;stroke:currentColor;stroke-width:1.5;stroke-dasharray:4 4;stroke-linecap:round}.eiw-no-unread{height:35px;padding-top:5px;display:flex;align-items:center;gap:8px;color:var(--brand);font-size:10px;font-weight:650}.eiw-no-unread:before,.eiw-no-unread:after{content:"";height:1px;background:var(--brand);flex:1}
    #${ROOT_ID} .eiw-all-day{display:flex;align-items:flex-start;gap:6px;margin:4px 0 9px}
    #${ROOT_ID} .eiw-day{flex:1;display:flex;flex-wrap:wrap;align-content:flex-start;gap:5px;padding:0;overflow:hidden;max-height:30px}
    #${ROOT_ID} .eiw-day.expanded{max-height:none}.eiw-pill{max-width:min(240px,100%)}
    #${ROOT_ID} .eiw-day-toggle{display:none;flex:none}.eiw-day-toggle.visible{display:block}
    #${ROOT_ID} .eiw-strip{height:70px;margin:19px 0 10px;touch-action:none;user-select:none;cursor:crosshair}
    #${ROOT_ID} .eiw-selection{position:absolute;top:6px;height:54px;border:2px dashed var(--brand);background:color-mix(in srgb,var(--brand) 12%,transparent);border-radius:5px;pointer-events:none}
    #${ROOT_ID} .eiw-composer{display:grid;grid-template-columns:minmax(110px,1fr) auto;gap:6px;align-items:center;padding:8px;border:1px solid var(--brand);border-radius:8px;background:var(--bg);margin:8px 0}
    #${ROOT_ID} .eiw-composer input{min-width:0;height:30px;border:1px solid var(--line);border-radius:5px;padding:0 8px;background:var(--bg)}
    #${ROOT_ID} .eiw-kinds{display:flex;gap:4px;flex-wrap:wrap}.eiw-kinds button{padding:3px 7px}
    #${ROOT_ID} .eiw-cf{height:min(355px,42vh);overflow:auto;overscroll-behavior:contain;padding:4px 3px;scrollbar-width:thin}
    #${ROOT_ID} .eiw-cfst{display:flex;flex-direction:column;gap:7px}.eiw-card{position:relative!important;transform:none!important;opacity:1!important;height:auto;min-height:76px;padding:9px 40px 8px 11px;display:block;flex:none}
    #${ROOT_ID} .eiw-card-title{height:auto;min-height:19px;line-height:19px;white-space:normal;overflow-wrap:anywhere;overflow:visible;text-overflow:clip;cursor:text;outline:none}
    #${ROOT_ID} .eiw-reply{display:block;margin-top:2px;text-align:left;color:var(--mute);font-size:9px;line-height:1.2;white-space:normal}.eiw-reply b{font-size:11px;color:var(--ink)}
    #${ROOT_ID} .eiw-open{position:absolute;right:7px;top:31px}.eiw-open svg{width:17px;height:17px;stroke:currentColor;fill:none;stroke-width:1.45;stroke-linecap:round;stroke-linejoin:round}.eiw-drag-edge{position:absolute;left:0;top:0;bottom:0;width:13px;cursor:grab;touch-action:none}.eiw-drag-edge:active{cursor:grabbing}
    #${ROOT_ID} .eiw-age{position:absolute;left:9px;top:16px;width:54px;text-align:center}.eiw-age b{display:block;font-size:18px;line-height:1}.eiw-age span{font-size:9px;color:var(--mute)}.eiw-card.waiting{padding-left:70px}
    #${ROOT_ID} .eiw-people{display:flex;gap:0;height:18px;overflow:hidden}.eiw-person+.eiw-person:before{content:"·";padding:0 5px;color:var(--mute)}
    #${ROOT_ID} .eiw-kind-icon{width:14px;height:14px;stroke:currentColor;fill:none;stroke-width:1.4;stroke-linecap:round;stroke-linejoin:round;vertical-align:-2px;flex:none;margin-right:4px}
    #${ROOT_ID} .eiw-part{display:flex;flex-direction:column;align-items:center;justify-content:center}
    #${ROOT_ID} .eiw-bname.overlap-hidden{visibility:hidden}
    #${ROOT_ID} .eiw-tags{margin-top:2px}.eiw-tag{background:var(--tag-bg,color-mix(in srgb,var(--orange) 18%,var(--bg)));color:var(--tag-fg,color-mix(in srgb,var(--orange) 75%,var(--ink)));border:1px solid var(--tag-border,transparent)}
    @container(max-width:519px){#${ROOT_ID} .eiw-summary{font-size:12px;max-width:none}#${ROOT_ID} .eiw-summary b{font-size:17px}#${ROOT_ID} .eiw-panel{padding-inline:8px}#${ROOT_ID} .eiw-composer{grid-template-columns:1fr}.eiw-bname{display:block}.eiw-bcount{display:block!important;top:32px}#${ROOT_ID} .eiw-line{--axis-y:23px}}
  `);

  function classify(title) {
    const t = title.toLowerCase();
    if (/focus|write|draft|review/.test(t)) return 'focus';
    if (/lunch|break|birthday|out of office/.test(t)) return 'break';
    if (/admin|timesheet|pay|deadline|due/.test(t)) return 'admin';
    return 'meeting';
  }

  function parseDateTitle(title) {
    if (!title) return null;
    const cleaned = title.replace(/^(Mon|Tue|Wed|Thu|Fri|Sat|Sun)\s+/i, '');
    const date = new Date(cleaned);
    return Number.isNaN(date.getTime()) ? null : date;
  }

  function rowDate(row, group) {
    const timestamp = row.querySelector('time[datetime]')?.getAttribute('datetime');
    if (timestamp) { const date = parseDateTitle(timestamp); if (date) return date; }
    const tokens = [...row.querySelectorAll('span,time')].map(n => n.textContent.trim()).filter(Boolean);
    const clock = tokens.find(t => /^\d{1,2}:\d{2}\s*[AP]M$/i.test(t));
    if (clock && /^(today|yesterday)$/i.test(group || '')) {
      const date = new Date(`${todayKey()} ${clock}`);
      if (/yesterday/i.test(group)) date.setDate(date.getDate() - 1);
      return date;
    }
    const dated = tokens.find(t => /^(?:Mon|Tue|Wed|Thu|Fri|Sat|Sun)?\s*(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\s+\d{1,2}/i.test(t));
    if (!dated) return null;
    const date = parseDateTitle(dated);
    if (date && !/\b20\d{2}\b/.test(dated)) {
      date.setFullYear(new Date().getFullYear());
      if (date > new Date()) date.setFullYear(date.getFullYear() - 1);
    }
    return date;
  }

  function scrapeMessages(target = scanTarget || cache) {
    const list = messageList();
    if (!list) return false;
    let changed = false;
    let currentGroup = target === scanTarget ? scanGroup : '';
    const stream = list.querySelector('[data-testid="virtuoso-item-list"]') || list;
    const seenIds = [];
    [...stream.querySelectorAll('[id^="groupHeader"], [role="option"][data-convid]')].forEach(el => {
      if (el.id.startsWith('groupHeader')) {
        currentGroup = el.getAttribute('aria-label') || el.textContent.trim();
        if (target === scanTarget) {
          scanGroup = currentGroup;
          if (currentGroup && !scanGroupOrder.includes(currentGroup)) scanGroupOrder.push(currentGroup);
        }
        return;
      }
      const id = el.dataset.convid;
      if (!id) return;
      seenIds.push(id);
      const mark = el.querySelector('button[title="Mark as read"],button[aria-label="Mark as read"]');
      const unread = !!mark || /^Unread\b/i.test(el.getAttribute('aria-label') || '');
      const categoryNodes = [...el.querySelectorAll('[aria-label^="Search for all messages with the category"], .fui-Tag__primaryText')];
      const categoryStyles = categoryNodes.map(n => {
        const name = n.textContent.trim();
        if (!name) return null;
        const tag = n.closest('.fui-Tag, [aria-label^="Search for all messages with the category"], [title^="Search for all messages with the category"]') || n;
        const canCache = typeof categoryStyleCache !== 'undefined' && (typeof themeDirty === 'undefined' || !themeDirty);
        if (canCache) {
          const cached = categoryStyleCache.get(tag);
          if (cached && cached.name === name) return cached;
        }
        const style = getComputedStyle(tag);
        const entry = { name, bg: style.backgroundColor, color: style.color, border: style.borderColor };
        if (typeof categoryStyleCache !== 'undefined' && !tag.matches?.(':hover')) categoryStyleCache.set(tag, entry);
        return entry;
      }).filter(Boolean);
      const categories = [...new Set(categoryStyles.map(x => x.name))];
      let spans = null;
      const getSpans = () => (spans ||= [...el.querySelectorAll('span')]);
      const styles = new Map();
      const fontSize = n => { if (!styles.has(n)) styles.set(n, getComputedStyle(n).fontSize); return styles.get(n); };
      const sender = el.querySelector('span[title*="@"]')?.textContent.trim() ||
        el.querySelector('.ESO13 span, .JBWmn span')?.textContent.trim() ||
        getSpans().find(n => visible(n) && fontSize(n) === '14px' && !n.className.includes('Avatar'))?.textContent.trim() || 'Unknown sender';
      // Compact rows put category tags before the subject and omit .TtcXM.
      // Read the subject container first; never let a tag or its wrapper become a title.
      const isSubject = n => !n.closest('.fui-Tag, [aria-label^="Search for all messages with the category"], [title^="Search for all messages with the category"]') &&
        !n.querySelector('.fui-Tag__primaryText') && !n.closest('button, [role="checkbox"], .fui-Avatar') &&
        n.textContent.trim() && !categories.includes(n.textContent.trim());
      const subject = [...el.querySelectorAll('.TtcXM, .IjzWp > .YVHQ3')].find(isSubject)?.textContent.trim() ||
        getSpans().find(n => isSubject(n) && !n.querySelector('span') && visible(n) && fontSize(n) === '13px' && n.textContent.trim() !== sender)?.textContent.trim() || '(no subject)';
      const dated = [...el.querySelectorAll('[title]')].find(n => /\b20\d{2}\b/.test(n.title) && /\d{1,2}:\d{2}/.test(n.title));
      const date = parseDateTitle(dated?.title) || rowDate(el, currentGroup);
      const old = target.get(id) || cache.get(id) || {};
      const next = { id, unread, categories, categoryStyles, sender, subject, date: date || old.date || null, group: currentGroup || old.group || '', row: el };
      const stylesChanged = (old.categoryStyles?.length || 0) !== next.categoryStyles.length ||
        next.categoryStyles.some((s, i) => {
          const o = old.categoryStyles?.[i];
          return !o || o.name !== s.name || o.bg !== s.bg || o.color !== s.color || o.border !== s.border;
        });
      if (!old.id || old.unread !== next.unread || old.subject !== next.subject || old.sender !== next.sender || old.group !== next.group || String(old.date) !== String(next.date) || old.categories?.join('\n') !== next.categories.join('\n') || stylesChanged) changed = true;
      target.set(id, next);
    });
    // If a visible row vanished while the list did not scroll, shrank in height, and neighboring
    // rows survived, it was archived, deleted, or moved out of the Inbox — evict it from cache.
    if (target === cache && typeof lastVisibleIds !== 'undefined') {
      const scroller = list.querySelector?.('[data-testid="virtuoso-scroller"]');
      const scrollTop = scroller ? scroller.scrollTop : -1;
      const scrollHeight = scroller ? scroller.scrollHeight : -1;
      const recentlyScrolled = typeof lastUserScroll !== 'undefined' && Date.now() - lastUserScroll < 500;
      if (scroller && !recentlyScrolled && lastVisibleScrollTop >= 0 && Math.abs(scrollTop - lastVisibleScrollTop) <= 4 && lastVisibleScrollHeight > 0 && scrollHeight < lastVisibleScrollHeight && seenIds.length > 0 && lastVisibleIds.length > 0) {
        const currentSet = new Set(seenIds);
        const hasOverlap = lastVisibleIds.some(id => currentSet.has(id));
        if (hasOverlap) {
          for (const prevId of lastVisibleIds) {
            if (!currentSet.has(prevId) && cache.delete(prevId)) changed = true;
          }
        }
      }
      if (scroller) {
        lastVisibleIds = seenIds;
        lastVisibleScrollTop = scrollTop;
        lastVisibleScrollHeight = scrollHeight;
      }
    }
    return changed;
  }

  function parseClock(text) {
    const match = String(text).trim().match(/^(\d{1,2})(?::(\d{2}))?\s*([AP]M)?$/i);
    if (!match) return null;
    let hour = +match[1]; const minute = +(match[2] || 0), period = match[3]?.toUpperCase();
    if (minute > 59 || (period ? hour < 1 || hour > 12 : hour > 23)) return null;
    if (period) hour = hour % 12 + (period === 'PM' ? 12 : 0);
    return hour * 60 + minute;
  }
  function parseTimeRange(text) {
    const parts = String(text).replace(/[\u00a0\u202f]/g, ' ').split(/\s*[–—-]\s*/);
    if (parts.length > 2) return null;
    // In "9:00 – 10:00 AM", Outlook may print the period only on the second clock.
    if (parts.length === 2 && /[AP]M$/i.test(parts[1]) && !/[AP]M$/i.test(parts[0])) parts[0] += ' ' + parts[1].match(/[AP]M$/i)[0];
    const start = parseClock(parts[0]);
    if (start === null) return null;
    const end = parts.length === 2 ? parseClock(parts[1]) : null;
    if (parts.length === 2 && (end === null || end <= start)) return null;
    return { start, end };
  }
  function parseDuration(text) {
    const value = String(text).trim().toLowerCase();
    if (!/^(?:(?:\d+(?:\.\d+)?)\s*(?:hours?|hrs?|h|minutes?|mins?|m)\s*)+$/.test(value)) return null;
    let minutes = 0;
    for (const match of value.matchAll(/(\d+(?:\.\d+)?)\s*(hours?|hrs?|h|minutes?|mins?|m)/g)) minutes += +match[1] * (/^h/.test(match[2]) ? 60 : 1);
    return minutes > 0 ? minutes : null;
  }

  function scrapeMyDay() {
    const drawer = document.querySelector('[data-app-section="DrawerPane"]');
    if (!drawer || !drawer.querySelector('[role="tab"][aria-selected="true"][name="Calendar"],#time-panel-pivot-Calendar[aria-selected="true"]')) return false;
    const lines = drawer.innerText.split('\n').map(x => x.trim()).filter(Boolean);
    const start = lines.indexOf('Today');
    if (start < 0) return false;
    let end = lines.indexOf('Tomorrow', start + 1);
    if (end < 0) end = lines.length;
    const slice = lines.slice(start + 1, end).filter(x => !/^(Fri|Sat|Sun|Mon|Tue|Wed|Thu),\s/.test(x));
    const events = [];
    for (let i = 0; i < slice.length; i++) {
      if (slice[i] === 'All day' && slice[i + 1]) {
        events.push({ allDay: true, title: slice[++i], kind: classify(slice[i]) });
      } else {
        const range = parseTimeRange(slice[i]);
        if (!range || !slice[i + 1]) continue;
        const title = slice[++i], duration = parseDuration(slice[i + 1] || '');
        if (duration !== null) i++;
        const estimated = range.end === null && duration === null;
        events.push({ allDay: false, title, start: range.start, end: range.end ?? range.start + (duration ?? 30), durationEstimated: estimated, kind: classify(title) });
      }
    }
    const changed = state.scheduleDate !== todayKey() || JSON.stringify(state.schedule) !== JSON.stringify(events);
    if (changed) {
      state.scheduleDate = todayKey();
      state.schedule = events;
      save();
    }
    return changed;
  }

  const outlookGroup = item => String(item?.group || '').trim();
  const isPinned = item => /^Pinned$/i.test(outlookGroup(item));
  const pinnedFirst = (a, b) => Number(isPinned(b)) - Number(isPinned(a));
  const orderByOutlookGroups = (items, groups) => {
    const rank = new Map(groups.map((name, index) => [name, index]));
    return [...items].sort((a, b) => (rank.get(outlookGroup(a[1])) ?? groups.length) - (rank.get(outlookGroup(b[1])) ?? groups.length));
  };

  function formatStamp(item, short = false) {
    if (!item?.date) return item?.group || 'Date unavailable';
    return item.date.toLocaleString([], short ? { month: 'short', day: 'numeric' } : { month: 'short', day: 'numeric', hour: 'numeric', minute: '2-digit' });
  }

  function formatUnreadEndpoint(item) {
    if (!item?.date) return item?.group || 'Date unavailable';
    const now = new Date(), today = new Date(now.getFullYear(), now.getMonth(), now.getDate());
    const day = new Date(item.date.getFullYear(), item.date.getMonth(), item.date.getDate());
    const distance = Math.round((today - day) / 864e5);
    const relative = distance === 0 ? 'Today' : distance === 1 ? 'Yesterday' : item.date.toLocaleDateString([], { month: 'short', day: 'numeric' });
    return `${relative}, ${item.date.toLocaleTimeString([], { hour: 'numeric', minute: '2-digit' })}`;
  }

  function timelineHTML(items) {
    if (!items.length) return `<div class="eiw-empty">${scanning ? 'Scanning the inbox…' : 'No inbox messages loaded yet.'}</div>`;
    const bucketMap = new Map();
    for (const item of items) {
      const name = outlookGroup(item);
      if (!name || isPinned(item)) continue;
      if (!bucketMap.has(name)) bucketMap.set(name, { name, items: [] });
      bucketMap.get(name).items.push(item);
    }
    const buckets = [...bucketMap.values()];
    const displayedItems = buckets.flatMap(bucket => bucket.items);
    if (!displayedItems.length) return `<div class="eiw-empty">${scanning ? 'Scanning Outlook groups…' : 'No Outlook inbox groups loaded yet.'}</div>`;
    const unread = displayedItems.filter(x => x.unread).sort((a, b) => (b.date?.getTime() || 0) - (a.date?.getTime() || 0));
    const newest = unread[0], oldest = unread[unread.length - 1];
    const oldestEmail = displayedItems.filter(x => x.date).sort((a,b) => a.date-b.date)[0];
    const groups = buckets.map(bucket => {
      bucket.items.sort((a,b) => (b.date?.getTime() || 0) - (a.date?.getTime() || 0));
      const count = bucket.items.length;
      const dots = bucket.items.map((item, i) => `<i class="eiw-dot${item.unread ? '' : ' read'}${item === newest ? ' newest' : ''}${item === oldest ? ' oldest' : ''}" style="left:${((i + .5) / bucket.items.length) * 100}%" title="${item.unread ? 'Unread' : 'Read'}: ${esc(item.subject)} — ${esc(formatStamp(item))}"></i>`).join('');
      const unreadCount = bucket.items.filter(x => x.unread).length;
      const countLabel = unreadCount ? `<b>${unreadCount}</b> / ${bucket.items.length}` : `${bucket.items.length}`;
      return `<div class="eiw-bucket" style="flex:${count}"><span class="eiw-bname">${bucket.name}</span><span class="eiw-bcount">${countLabel}</span>${dots}</div>`;
    }).join('');
    const footer = unread.length ? `<div class="eiw-ends"><span><b>Newest unread</b><br>${esc(formatUnreadEndpoint(newest))}</span><span class="eiw-oldest-label"><b>Oldest unread</b><br>${esc(formatUnreadEndpoint(oldest))}</span></div>` : '<div class="eiw-no-unread">No unread emails, woo!</div>';
    const connector = unread.length ? '<svg class="eiw-oldest-link" aria-hidden="true"><path/></svg>' : '';
    return `<div class="eiw-timeline">${connector}<div class="eiw-line">${groups}${oldestEmail ? `<span class="eiw-oldest-bound" title="Oldest cached conversation">${esc(oldestEmail.date.toLocaleDateString([], {month:'short',day:'numeric'}))}</span>` : ''}</div>${footer}</div>`;
  }

  function scheduleHTML() {
    const events = state.scheduleDate === todayKey() ? state.schedule : [];
    const allDay = events.filter(x => x.allDay);
    const timed = events.filter(x => !x.allDay).concat(state.localBlocks.filter(x => x.date === todayKey() && Number.isFinite(x.start) && Number.isFinite(x.end)));
    const dayStart = 8 * 60, dayEnd = 17 * 60, nowDate = new Date(), now = nowDate.getHours() * 60 + nowDate.getMinutes();
    const pos = m => Math.max(0, Math.min(100, (m - dayStart) / (dayEnd - dayStart) * 100));
    const hours = Array.from({length: 10}, (_, i) => `<i class="eiw-hour" style="left:${i / 9 * 100}%">${(i + 8) > 12 ? i - 4 : i + 8}</i>`).join('');
    const blocks = timed.filter(x => x.end > dayStart && x.start < dayEnd).map(x => `<div class="eiw-event ${x.kind}" title="${esc(x.title)}${x.durationEstimated ? ' · estimated duration: 30 min' : ''}" style="left:${pos(x.start)}%;width:${Math.max(1.5, pos(x.end) - pos(x.start))}%">${icon(x.kind)}${esc(x.title)}</div>`).join('');
    const upcoming = timed.filter(x => x.end > now).sort((a,b) => a.start-b.start)[0];
    const mins = upcoming ? Math.max(0, upcoming.start - now) : 0;
    const composer = pendingBlock ? `<div class="eiw-composer"><input data-block-title aria-label="Time block title" placeholder="What are you blocking time for?" value="${esc(pendingBlock.title || '')}"><div class="eiw-kinds">${[['meeting','Meeting'],['focus','Focus'],['admin','Admin'],['break','Break']].map(([k,l]) => `<button class="eiw-btn" data-save-kind="${k}">${icon(k)}${l}</button>`).join('')}<button class="eiw-btn" data-action="cancel-block">Cancel</button></div></div>` : '';
    return `<div class="eiw-hd"><b>Today · ${new Date().toLocaleDateString([], {month:'short',day:'numeric'})}</b><span class="eiw-note">Drag the timeline to block local time</span></div>
      <div class="eiw-all-day"><div class="eiw-day ${state.allDayExpanded ? 'expanded' : ''}">${allDay.length ? allDay.map(x => `<span class="eiw-pill">${icon(x.kind)}${esc(x.title)}</span>`).join('') : '<span class="eiw-note">No all-day events</span>'}</div><button class="eiw-btn eiw-day-toggle" data-action="all-day-toggle">${state.allDayExpanded ? 'Collapse' : 'All'}</button></div>
      <div class="eiw-strip" data-schedule-strip data-start="${dayStart}" data-end="${dayEnd}">${hours}${blocks}${now >= dayStart && now <= dayEnd ? `<i class="eiw-now" style="left:${pos(now)}%"></i>` : ''}<i class="eiw-selection" hidden></i></div>${composer}
      <div class="eiw-next">${upcoming ? `Next: ${esc(upcoming.title)} · ${mins ? `in ${mins}m` : 'now'}` : 'No upcoming timed event loaded'}</div>
      <div class="eiw-local-list">${state.localBlocks.filter(x => x.date === todayKey()).map(x => `<button data-remove-block="${esc(x.id)}" title="Remove local block">${esc(minutesLabel(x.start))} · ${esc(x.title)}</button>`).join('')}</div>`;
  }

  function minutesLabel(minutes) {
    const hour = Math.floor(minutes / 60), minute = minutes % 60;
    return new Date(2000, 0, 1, hour, minute).toLocaleTimeString([], { hour: 'numeric', minute: '2-digit' });
  }

  function focusHTML() {
    const part = PARTS[focus.part], total = part[1] * 60, remaining = Math.max(0, Math.ceil(total - focus.elapsed));
    const mm = String(Math.floor(remaining / 60)).padStart(2, '0'), ss = String(remaining % 60).padStart(2, '0');
    const offset = 314 * (1 - Math.min(1, focus.elapsed / total));
    const labels = ['Focus finished', 'Rest finished', 'Focus finished', 'Cycle complete'];
    const next = ['Start rest', 'Start focus 2', 'Start break', 'Start new cycle'];
    return `<div class="eiw-focus"><div class="eiw-ring"><svg viewBox="0 0 120 120"><circle class="back" cx="60" cy="60" r="50"/><circle class="fill" cx="60" cy="60" r="50" style="stroke-dashoffset:${offset}"/></svg><div class="eiw-clock"><b>${mm}:${ss}</b><span>${part[2]}</span></div></div>
      <div class="eiw-focus-side"><div class="eiw-parts">${PARTS.map((x,i) => `<div class="eiw-part ${x[0] === 'break' ? 'break' : ''} ${i === focus.part ? 'current' : ''}" style="flex:${x[1]}">${icon(x[0])}${x[1]}m</div>`).join('')}</div><div class="eiw-controls"><button class="eiw-btn" data-action="focus-toggle">${focus.running ? 'Pause' : 'Start'}</button><button class="eiw-btn" data-action="focus-skip">Skip</button><button class="eiw-btn" data-action="focus-reset">Reset</button></div></div>
      ${focus.finished ? `<div class="eiw-finish"><b>${labels[focus.part]}</b><p>The timer is paused and waiting for you.</p><button class="eiw-btn" data-action="focus-next">${next[focus.part]}</button></div>` : ''}</div>`;
  }

  function todoItems(kind) {
    const prefix = kind === 'self' ? /^Self\s*:\s*/i : /^Waiting(?:\s+on)?\s*:\s*/i;
    return [...cache.values()].filter(x => x.categories.some(c => prefix.test(c))).map(x => {
      const main = x.categories.find(c => prefix.test(c)) || (kind === 'self' ? 'Self' : 'Waiting');
      return Object.assign({}, x, { mainCategory: main, action: main.replace(prefix, '').trim() || (kind === 'self' ? 'Follow up' : 'Reply'), extras: x.categories.filter(c => c !== main), days: x.date ? Math.max(0, Math.floor((Date.now() - x.date) / 864e5)) : 0 });
    });
  }

  function todoHTML() {
    const selfItems = todoItems('self'), waitingItems = todoItems('waiting');
    let items = state.todo === 'self' ? selfItems : waitingItems;
    if (state.todo === 'waiting') items.sort((a,b) => pinnedFirst(a,b) || b.days-a.days);
    else if (state.selfSort === 'recent') items.sort((a,b) => pinnedFirst(a,b) || (b.date?.getTime() || 0) - (a.date?.getTime() || 0));
    else if (state.selfOrder.length) {
      const rank = new Map(state.selfOrder.map((id, i) => [id, i]));
      items.sort((a,b) => pinnedFirst(a,b) || (rank.get(a.id) ?? Infinity) - (rank.get(b.id) ?? Infinity));
    } else items.sort(pinnedFirst);
    const cards = items.map(x => {
      const title = state.titleEdits[x.id] || x.subject;
      const people = x.sender.split(/\s*;\s*/).filter(Boolean).map(p => `<span class="eiw-person">${esc(p)}</span>`).join('');
      const styleFor = name => x.categoryStyles?.find(s => s.name === name) || {};
      const tag = (name, cls = '') => { const s = styleFor(name); return `<span class="eiw-tag ${cls}" style="--tag-bg:${esc(s.bg || '')};--tag-fg:${esc(s.color || '')};--tag-border:${esc(s.border || '')}">${esc(name)}</span>`; };
      const reply = x.date ? `<span class="eiw-reply"><i>Last reply:</i> ${x.date.toLocaleDateString([], {month:'short',day:'numeric'})} · <b>${x.days}</b> days ago</span>` : '';
      const age = state.todo === 'waiting' ? `<span class="eiw-age"><b>${x.days}d</b><span>days ago</span></span>` : '';
      return `<article class="eiw-card ${state.todo === 'waiting' ? 'waiting' : ''} ${x.days > 30 ? 'overdue' : ''}" data-message-id="${esc(x.id)}">${state.todo === 'self' && state.selfSort === 'custom' ? '<span class="eiw-drag-edge" data-drag-edge title="Drag the left edge to reorder"></span>' : ''}${age}<div class="eiw-card-title" data-edit-title="${esc(x.id)}" contenteditable="true" spellcheck="false">${esc(title)}</div>${reply}<div class="eiw-people">${people}</div><div class="eiw-tags">${tag(x.mainCategory || x.action, 'main')}${x.extras.map(t => tag(t, 'extra')).join('')}</div><button class="eiw-open" data-open-message="${esc(x.id)}" title="View message" aria-label="View message: ${esc(title)}"><svg viewBox="0 0 18 18" aria-hidden="true"><path d="M7 4H4.5A1.5 1.5 0 0 0 3 5.5v8A1.5 1.5 0 0 0 4.5 15h8a1.5 1.5 0 0 0 1.5-1.5V11"/><path d="M9 3h6v6M15 3 8 10"/></svg></button></article>`;
    }).join('');
    const sortToggle = state.todo === 'self' ? `<div class="eiw-switch eiw-sort"><button data-self-sort="custom" aria-pressed="${state.selfSort === 'custom'}">Custom</button><button data-self-sort="recent" aria-pressed="${state.selfSort === 'recent'}">Recent</button></div>` : '';
    return `<div class="eiw-hd"><div class="eiw-switch"><button data-todo="self" aria-pressed="${state.todo === 'self'}">Self ${selfItems.length}</button><button data-todo="waiting" aria-pressed="${state.todo === 'waiting'}">Waiting ${waitingItems.length}</button></div>${sortToggle}</div><div class="eiw-cf" data-flow><div class="eiw-cfst">${cards || `<div class="eiw-empty">No inbox messages have this category.</div>`}</div></div>`;
  }

  function panelHTML() {
    const items = [...cache.values()];
    if (state.tab === 'timeline') return timelineHTML(items);
    if (state.tab === 'schedule') return scheduleHTML();
    if (state.tab === 'focus') return focusHTML();
    return todoHTML();
  }

  function render(force = false) {
    if (!root) return;
    if (!force && interactionActive()) { renderPending = true; return; }
    renderPending = false;
    const collapsedStr = String(state.collapsed);
    if (root.dataset.collapsed !== collapsedStr) root.dataset.collapsed = collapsedStr;
    const nextPanelHtml = state.collapsed ? '' : panelHTML();
    const panel = root.querySelector('.eiw-panel');
    const canPatchPanel = !!panel && typeof panel.contains === 'function' && typeof root.querySelectorAll === 'function';
    if (!canPatchPanel) {
      const scrolls = ['.eiw-panel', '[data-flow]'].map(selector => [selector, root.querySelector(selector)?.scrollTop || 0]);
      const active = root.contains(document.activeElement) ? document.activeElement : null;
      const focusKey = active ? ['data-action', 'data-tab', 'data-todo', 'data-self-sort', 'data-open-message'].find(k => active.hasAttribute(k)) : null;
      const focusValue = focusKey ? active.getAttribute(focusKey) : null;
      if (typeof lastPanelHtml !== 'undefined') lastPanelHtml = nextPanelHtml;
      setMarkup(root, `<div class="eiw-shell"><div class="eiw-top"><span class="eiw-title">Widgets</span><span class="eiw-summary"><b></b> unread<span class="eiw-summary-total"> / <b class="eiw-inbox-total"></b><span class="eiw-count-source"></span></span></span><button class="eiw-iconbtn eiw-refresh" data-action="scan" title="Full refresh of the current inbox view" aria-label="Full refresh of the current inbox view"><svg viewBox="0 0 16 16" aria-hidden="true"><path d="M13.5 8A5.5 5.5 0 1 1 11.9 4.1"/><path d="M13.5 2v4h-4"/></svg></button><button class="eiw-iconbtn eiw-collapse" data-action="collapse" aria-expanded="${!state.collapsed}" aria-label="${state.collapsed ? 'Open' : 'Close'} Widgets"></button></div><div class="eiw-tabs" role="tablist">${[['timeline','Unread'],['schedule','Schedule'],['focus','Focus'],['todo','To-do']].map(([id,label]) => `<button class="eiw-tab" role="tab" data-tab="${id}" aria-selected="${state.tab === id}">${label}</button>`).join('')}</div><div class="eiw-panel" role="tabpanel">${nextPanelHtml}</div></div>`);
      for (const [selector, top] of scrolls) {
        if (top > 0) { const el = root.querySelector(selector); if (el) el.scrollTop = top; }
      }
      if (focusKey) [...root.querySelectorAll(`[${focusKey}]`)].find(el => el.getAttribute(focusKey) === focusValue)?.focus({ preventScroll: true });
    } else {
      const collapseBtn = root.querySelector('.eiw-collapse');
      if (collapseBtn && typeof collapseBtn.getAttribute === 'function') {
        const exp = String(!state.collapsed);
        const lbl = `${state.collapsed ? 'Open' : 'Close'} Widgets`;
        if (collapseBtn.getAttribute('aria-expanded') !== exp) collapseBtn.setAttribute('aria-expanded', exp);
        if (collapseBtn.getAttribute('aria-label') !== lbl) collapseBtn.setAttribute('aria-label', lbl);
      }
      for (const tabBtn of root.querySelectorAll('.eiw-tab')) {
        const sel = String(tabBtn.dataset.tab === state.tab);
        if (tabBtn.getAttribute('aria-selected') !== sel) tabBtn.setAttribute('aria-selected', sel);
      }
      const prevHtml = typeof lastPanelHtml !== 'undefined' ? lastPanelHtml : null;
      if (nextPanelHtml !== prevHtml) {
        const scrolls = ['.eiw-panel', '[data-flow]'].map(selector => [selector, root.querySelector(selector)?.scrollTop || 0]);
        const active = panel.contains(document.activeElement) ? document.activeElement : null;
        const focusKey = active ? ['data-action', 'data-tab', 'data-todo', 'data-self-sort', 'data-open-message'].find(k => active.hasAttribute(k)) : null;
        const focusValue = focusKey ? active.getAttribute(focusKey) : null;
        if (typeof lastPanelHtml !== 'undefined') lastPanelHtml = nextPanelHtml;
        setMarkup(panel, nextPanelHtml);
        for (const [selector, top] of scrolls) {
          if (top > 0) { const el = root.querySelector(selector); if (el) el.scrollTop = top; }
        }
        if (focusKey) [...panel.querySelectorAll(`[${focusKey}]`)].find(el => el.getAttribute(focusKey) === focusValue)?.focus({ preventScroll: true });
      }
    }
    updateSummary();
    queueGeometry();
  }

  function queueGeometry() {
    if (geometryFrame || document.hidden) return;
    geometryFrame = requestAnimationFrame(() => { geometryFrame = 0; syncGeometryAndTheme(); initAllDay(); hideOverlappingTimelineLabels(); syncOldestUnreadConnector(); });
  }

  function syncGeometryAndTheme() {
    if (!root?.isConnected) return;
    const region = messageList()?.querySelector('[role="complementary"]');
    if (region) {
      const rr = region.getBoundingClientRect(), hr = root.parentElement.getBoundingClientRect();
      const left = Math.max(0, rr.left - hr.left);
      const width = `${Math.max(0, Math.min(rr.width, hr.width - left))}px`, margin = `${left}px`;
      if (root.style.width !== width) root.style.width = width;
      if (root.style.marginLeft !== margin) root.style.marginLeft = margin;
    }
    if (!themeDirty) return;
    const newMail = [...document.querySelectorAll('[data-app-section="Ribbon"] button')].find(b => (b.getAttribute('aria-label') || b.textContent.trim()) === 'New mail');
    if (newMail) { const s = getComputedStyle(newMail); root.style.setProperty('--brand', s.backgroundColor); root.style.setProperty('--on-brand', s.color); themeDirty = false; }
  }

  function initAllDay() {
    const day = root?.querySelector('.eiw-day'), toggle = root?.querySelector('.eiw-day-toggle');
    if (day && toggle && (day.scrollHeight > day.clientHeight + 2 || state.allDayExpanded)) toggle.classList.add('visible');
  }

  function syncOldestUnreadConnector() {
    const timeline = root?.querySelector('.eiw-timeline');
    const dot = timeline?.querySelector('.eiw-dot.oldest');
    const label = timeline?.querySelector('.eiw-oldest-label');
    const svg = timeline?.querySelector('.eiw-oldest-link');
    const path = svg?.querySelector('path');
    if (!timeline || !dot || !label || !svg || !path) return;
    const tr = timeline.getBoundingClientRect(), dr = dot.getBoundingClientRect(), lr = label.getBoundingClientRect();
    const startX = dr.left + dr.width / 2 - tr.left;
    const startY = dr.top + dr.height / 2 - tr.top;
    const labelCenter = lr.left + lr.width / 2 - tr.left;
    const direction = labelCenter >= startX ? 1 : -1;
    const endX = (direction > 0 ? lr.left - 7 : lr.right + 7) - tr.left;
    const endY = lr.top + Math.min(9, lr.height / 2) - tr.top;
    const run = Math.abs(endX - startX), drop = Math.max(0, endY - startY);
    const cornerRadius = Math.min(13, Math.max(3, drop * .32), drop / 2, run * .35);
    const verticalEndY = endY - cornerRadius;
    const horizontalStartX = startX + direction * cornerRadius;
    svg.setAttribute('viewBox', `0 0 ${tr.width} ${tr.height}`);
    path.setAttribute('d', `M ${startX} ${startY} L ${startX} ${verticalEndY} Q ${startX} ${endY} ${horizontalStartX} ${endY} L ${endX} ${endY}`);
  }

  function hideOverlappingTimelineLabels() {
    const allLabels = [...(root?.querySelectorAll('.eiw-bname') || [])];
    if (!allLabels.length) return;
    // Batch all geometry reads before mutating classes to prevent per-label layout thrashing.
    const measured = allLabels.map(label => ({ label, rect: label.getBoundingClientRect() }))
      .filter(({ rect }) => rect.width > 0 || rect.height > 0);
    let previous = null;
    const hideFlags = measured.map(({ rect }) => {
      const overlap = !!previous && rect.left < previous.right + 3 && rect.right > previous.left - 3;
      if (!overlap) previous = rect;
      return overlap;
    });
    measured.forEach(({ label }, i) => {
      const hide = hideFlags[i];
      if (label.classList.contains('overlap-hidden') !== hide) label.classList.toggle('overlap-hidden', hide);
    });
  }

  function scheduleRender() {
    if (renderTimer || scanning || document.hidden) return;
    renderTimer = setTimeout(() => {
      renderTimer = 0;
      if (!document.hidden && !scanning) mount();
    }, 120);
  }

  function queueScan(force = false, delay = 600, initial = false) {
    clearTimeout(scanTimer);
    scanTimer = setTimeout(() => {
      scanTimer = 0;
      if (interactionActive() || Date.now() - lastUserScroll < 1200) { queueScan(force, 1500, initial); return; }
      void scanAllMessages(force, initial);
    }, delay);
  }

  function openMyDayForScheduleRefresh() {
    const drawer = document.querySelector('[data-app-section="DrawerPane"]');
    if (drawer && visible(drawer)) return false;
    const button = [...document.querySelectorAll('button[aria-label], button[title]')].find(el =>
      visible(el) && [el.getAttribute('aria-label'), el.getAttribute('title')].some(label => /^My Day$/i.test(label || '')));
    if (!button) return false;
    button.click();
    return true;
  }

  function closeMyDayAfterScheduleRefresh() {
    if (!scheduleRefreshOpenedMyDay) return false;
    const drawer = document.querySelector('[data-app-section="DrawerPane"]');
    if (!drawer || !visible(drawer)) return false;
    const button = [...drawer.querySelectorAll('button')].find(el =>
      visible(el) && [el.getAttribute('aria-label'), el.getAttribute('title'), el.textContent]
        .some(label => /^Close$/i.test(label?.trim() || '')));
    if (!button) return false;
    scheduleRefreshOpenedMyDay = false;
    button.click();
    return true;
  }

  function queueInitialRefresh() {
    if (initialRefreshDone || initialRefreshQueued || !widgetContext() || state.collapsed) return;
    initialRefreshQueued = true;
    queueScan(true, 250, true);
  }

  async function refreshScheduleFromMyDay() {
    const generation = ++scheduleRefreshGeneration;
    const opened = openMyDayForScheduleRefresh();
    scheduleRefreshOpenedMyDay = opened;
    const valid = () => generation === scheduleRefreshGeneration && widgetContext() && !state.collapsed && state.tab === 'schedule' && !document.hidden;
    const ready = () => {
      const drawer = document.querySelector('[data-app-section="DrawerPane"]');
      return drawer && drawer.querySelector('[role="tab"][aria-selected="true"][name="Calendar"],#time-panel-pivot-Calendar[aria-selected="true"]') && /(^|\n)Today(\n|$)/.test(drawer.innerText);
    };
    try {
      if (opened) await delay(350);
      const deadline = Date.now() + 5000;
      while (valid() && Date.now() < deadline) {
        if (ready()) { scrapeMyDay(); render(); return true; }
        await delay(150);
      }
      return false;
    } finally {
      if (opened) closeMyDayAfterScheduleRefresh();
    }
  }

  function mount(scrape = true) {
    lastMountAt = Date.now();
    syncAccount();
    if (!widgetContext()) {
      activeDrag?.();
      resizeObserver?.disconnect();
      document.getElementById(ROOT_ID)?.remove();
      root = null;
      lastPanelHtml = null;
      scanGeneration++;
      /* Outlook replaces its virtual list when leaving search or another folder. Preserve the
         completed inbox snapshot; returning should restore it, not traverse the new list. */
      scannedScroller = null;
      return;
    }
    const list = messageList();
    const region = list ? [...list.querySelectorAll('[role="complementary"]')].find(visible) || list.querySelector('[role="complementary"]') : null;
    if (!list || !region) return;
    const host = region.parentElement;
    if (!host) return;
    let created = false;
    if (!root || !root.isConnected) {
      resizeObserver?.disconnect();
      root = document.createElement('section'); root.id = ROOT_ID; root.setAttribute('aria-label', 'Widgets');
      lastPanelHtml = null;
      host.insertBefore(root, region); bind(); resizeObserver?.observe(root); created = true;
    } else if (root.parentElement !== host || root.nextElementSibling !== region) host.insertBefore(root, region);
    const scroller = list.querySelector('[data-testid="virtuoso-scroller"]');
    if (scroller !== observedScroller) {
      observedScroller?.removeEventListener('scroll', onListScroll);
      observedScroller = scroller;
      scroller?.addEventListener('scroll', onListScroll, { passive: true });
    }
    const messagesChanged = scrape && !state.collapsed && !scanning ? scrapeMessages() : false;
    const scheduleChanged = scrape && !state.collapsed && state.tab === 'schedule' ? scrapeMyDay() : false;
    // Counts update in place even while an editor or drag defers panel replacement.
    if (!state.collapsed) updateSummary();
    if (created || messagesChanged || scheduleChanged) render(); else queueGeometry();
    queueInitialRefresh();
    if (created && !state.collapsed && state.tab === 'schedule') void refreshScheduleFromMyDay();
    // After the one startup traversal, background updates never move Outlook's list.
  }
  function checkCollapsedCounts() {
    if (!state.collapsed || document.hidden || scanning || !widgetContext()) return;
    let discovered = false;
    for (const row of messageList()?.querySelectorAll('[role="option"][data-convid]') || []) {
      const item = cache.get(row.dataset.convid);
      if (!item) { discovered = true; continue; }
      item.unread = !!row.querySelector('button[title="Mark as read"],button[aria-label="Mark as read"]') ||
        /^Unread\b/i.test(row.getAttribute('aria-label') || '');
    }
    // Parse the visible rows fully only when a new conversation needs adding.
    if (discovered) scrapeMessages();
  }

  let scrollRenderTimer = 0;
  function onListScroll() {
    if (scanning) return;
    lastUserScroll = Date.now();
    clearTimeout(scrollRenderTimer);
    scrollRenderTimer = setTimeout(() => {
      scrollRenderTimer = 0;
      if (!document.hidden && !scanning) scheduleRender();
    }, 250);
  }

  const delay = ms => new Promise(resolve => setTimeout(resolve, ms));
  const listSignature = scroller => [...scroller.querySelectorAll('[role="option"][data-convid]')].map(el => el.dataset.convid).join('|');
  const scanSignature = scroller => `${scroller.scrollHeight}:${listSignature(scroller)}`;
  function settleVirtualList(scroller, valid, beforeScroll = null) {
    return new Promise(resolve => {
      let timer = 0, finished = false;
      const started = Date.now();
      let lastChange = started, signature = scanSignature(scroller);
      let changed = beforeScroll === null || signature !== beforeScroll;
      const finish = result => {
        finished = true; clearTimeout(timer); watcher.disconnect(); resolve(result);
      };
      const check = () => {
        if (finished) return;
        clearTimeout(timer);
        if (!valid()) { finish(false); return; }
        const now = Date.now(), next = scanSignature(scroller);
        if (next !== signature) { signature = next; changed = true; lastChange = now; }
        const busy = scroller.querySelector('[aria-busy="true"], [role="progressbar"]');
        // Settle quickly after real rendering. If a scroll produced no new rows, allow extra
        // time for Outlook to react before accepting an unchanged (e.g. overscanned) viewport.
        if (!busy && now - lastChange >= 48 && (changed || now - started >= 160)) { finish(true); return; }
        if (now - started >= 1500) { finish(false); return; }
        timer = setTimeout(check, 24);
      };
      const watcher = new MutationObserver(() => { lastChange = Date.now(); check(); });
      watcher.observe(scroller, { childList: true, subtree: true, characterData: true, attributes: true,
        attributeFilter: ['data-convid', 'aria-busy', 'aria-label', 'title'] });
      check();
    });
  }

  async function scanAllMessages(force, initial = false) {
    if (scanning || !dataLoadingAllowed() || document.hidden || interactionActive()) {
      if (initial) initialRefreshQueued = false;
      return false;
    }
    const scroller = messageList()?.querySelector('[data-testid="virtuoso-scroller"]');
    if (!scroller || (!force && scroller === scannedScroller)) {
      if (initial) initialRefreshQueued = false;
      return false;
    }
    const generation = ++scanGeneration, path = location.pathname, scope = storageKey;
    const valid = () => generation === scanGeneration && scope === storageKey && path === location.pathname &&
      dataLoadingAllowed() && !document.hidden && scroller.isConnected && messageList()?.querySelector('[data-testid="virtuoso-scroller"]') === scroller;
    scanning = true; scanComplete = false; scanProgress = 0;
    scanTarget = new Map();
    scanGroup = '';
    scanGroupOrder = [];
    const originalTop = scroller.scrollTop;
    scroller.setAttribute('data-erin-inbox-scan', '');
    let completed = false;
    const deadline = Date.now() + 90000;
    try {
      let beforeScroll = scroller.scrollTop ? scanSignature(scroller) : null;
      scroller.scrollTop = 0;
      let bottomPasses = 0, previousBottom = -1;
      while (valid() && Date.now() < deadline) {
        if (!await settleVirtualList(scroller, valid, beforeScroll) || !valid()) break;
        scrapeMessages();
        const max = Math.max(0, scroller.scrollHeight - scroller.clientHeight);
        scanProgress = max ? Math.min(99, Math.round(scroller.scrollTop / max * 100)) : 99;
        updateSummary();
        if (scroller.scrollTop >= max - 2) {
          bottomPasses = previousBottom === max ? bottomPasses + 1 : 0;
          previousBottom = max;
          if (bottomPasses >= 2) { completed = true; break; }
          await delay(250);
        } else bottomPasses = 0;
        const nextTop = Math.min(max, scroller.scrollTop + Math.max(100, Math.floor(scroller.clientHeight * .9)));
        beforeScroll = nextTop !== scroller.scrollTop ? scanSignature(scroller) : null;
        scroller.scrollTop = nextTop;
      }
      if (completed && valid()) {
        cache.clear(); for (const [id, item] of orderByOutlookGroups(scanTarget, scanGroupOrder)) cache.set(id, item);
        // A completed sweep reconciles the full Inbox view; clear any stale sidebar baseline if sidebar is absent.
        if (typeof inboxFolderCounts === 'function' && !inboxFolderCounts()) lastInboxCounts = null;
        countCacheSnapshot = { total: cache.size, unread: [...cache.values()].filter(x => x.unread).length };
        if (typeof lastUnreadById !== 'undefined') lastUnreadById = new Map([...cache].map(([id, item]) => [id, !!item.unread]));
        scannedScroller = scroller; scanComplete = true; scanProgress = 100;
        pruneState();
      }
    } catch (error) {
      console.warn('Outlook widgets: inbox scan interrupted', error);
    } finally {
      scanTarget = null;
      scanGroup = '';
      scanGroupOrder = [];
      // Never scroll a different folder after navigating away during a scan.
      if (path === location.pathname && scroller.isConnected) scroller.scrollTop = originalTop;
      scroller.removeAttribute('data-erin-inbox-scan');
      scanning = false;
      if (initial) {
        initialRefreshQueued = false;
        initialRefreshDone = scanComplete;
      }
      if (widgetContext()) render(); else mount(false);
      scheduleRender();
      if (!scanComplete && valid()) scannedScroller = scroller;
    }
    return completed && scanComplete;
  }

  function updateSummary(items = cache) {
    const summary = root?.querySelector('.eiw-summary');
    if (!summary) return;
    if (summary.hidden !== state.collapsed) summary.hidden = state.collapsed;
    if (state.collapsed) return;
    const folderCounts = inboxFolderCounts();
    const currentUnreadById = new Map();
    let cachedUnread = 0;
    for (const [id, item] of items) {
      const isUnread = !!item.unread;
      currentUnreadById.set(id, isUnread);
      if (isUnread) cachedUnread++;
    }
    const snapshot = { total: items.size, unread: cachedUnread };
    let counts = folderCounts;
    let sourceMode = 'folder';
    if (folderCounts) {
      lastInboxCounts = { ...folderCounts };
      countCacheSnapshot = snapshot;
    } else if (lastInboxCounts) {
      const prevMap = typeof lastUnreadById !== 'undefined' ? lastUnreadById : null;
      if (prevMap) {
        let delta = 0;
        const canCountNew = typeof scanComplete === 'undefined' || scanComplete;
        for (const [id, isUnread] of currentUnreadById) {
          if (prevMap.has(id)) {
            const wasUnread = prevMap.get(id);
            if (wasUnread !== isUnread) delta += isUnread ? 1 : -1;
          } else if (isUnread && canCountNew) {
            delta += 1;
          }
        }
        for (const [id, wasUnread] of prevMap) {
          if (wasUnread && !currentUnreadById.has(id)) delta -= 1;
        }
        lastInboxCounts = {
          total: lastInboxCounts.total,
          unread: Math.max(0, lastInboxCounts.unread + delta)
        };
      } else if (snapshot && countCacheSnapshot) {
        const unread = Math.max(0, lastInboxCounts.unread + snapshot.unread - countCacheSnapshot.unread);
        lastInboxCounts = { total: lastInboxCounts.total, unread };
      }
      countCacheSnapshot = snapshot;
      counts = lastInboxCounts;
      sourceMode = 'tracked';
    } else {
      counts = snapshot || { unread: null, total: null };
      countCacheSnapshot = snapshot;
      sourceMode = 'cache';
    }
    if (typeof lastUnreadById !== 'undefined') lastUnreadById = currentUnreadById;
    const { unread } = counts;
    const total = snapshot?.total;
    const values = summary.querySelectorAll('b');
    const unreadLabel = unread === null ? '—' : String(unread);
    if (values[0] && values[0].textContent !== unreadLabel) values[0].textContent = unreadLabel;
    const totalGroup = summary.querySelector('.eiw-summary-total');
    if (totalGroup && totalGroup.hidden) totalGroup.hidden = false;
    if (values[1] && values[1].textContent !== String(total)) values[1].textContent = String(total);
    const source = summary.querySelector('.eiw-count-source');
    const sourceLabel = ' conversations';
    if (source && source.textContent !== sourceLabel) source.textContent = sourceLabel;
    const countLabel = sourceMode === 'folder' ? 'Live unread count from the Inbox folder' : sourceMode === 'tracked'
      ? 'Last confirmed unread count, updated from visible changes while Outlook hides folder totals'
      : 'Folder totals unavailable; counts cover cached conversations only';
    const label = `${countLabel}. Conversation total counts cached Inbox conversations. ${scanning ? `Scanning current view: ${scanProgress}%` : 'Visible conversations update automatically; full refresh reconciles off-screen changes in the current view'}`;
    if (summary.title !== label) summary.title = label;
  }

  function scheduleSummary() {
    const collapsed = typeof state !== 'undefined' && state.collapsed;
    if (summaryTimer || document.hidden || collapsed || !widgetContext()) return;
    summaryTimer = setTimeout(() => {
      summaryTimer = 0;
      if (!document.hidden && !(typeof state !== 'undefined' && state.collapsed) && widgetContext()) updateSummary();
    }, 120);
  }

  function advanceFocus(now = Date.now()) {
    if (!focus.running) return false;
    focus.elapsed = Math.min(PARTS[focus.part][1] * 60, focus.elapsed + Math.max(0, now - focus.last) / 1000);
    focus.last = now;
    if (focus.elapsed >= PARTS[focus.part][1] * 60) { focus.running = false; focus.finished = true; clearInterval(focusTick); return true; }
    return false;
  }
  function updateFocusDisplay() {
    if (!root || state.collapsed || state.tab !== 'focus' || document.hidden) return;
    const total = PARTS[focus.part][1] * 60, remaining = Math.max(0, Math.ceil(total - focus.elapsed));
    const clock = root.querySelector('.eiw-clock b');
    const value = `${String(Math.floor(remaining / 60)).padStart(2, '0')}:${String(remaining % 60).padStart(2, '0')}`;
    if (clock && clock.textContent !== value) clock.textContent = value;
    root.querySelector('.eiw-ring .fill')?.style.setProperty('stroke-dashoffset', String(314 * (1 - Math.min(1, focus.elapsed / total))));
  }
  function startFocus(resume = false) {
    if (!resume) { focus.running = true; focus.finished = false; focus.last = Date.now(); }
    clearInterval(focusTick);
    const finished = advanceFocus();
    if (!finished && focus.running) focusTick = setInterval(() => {
      const ended = advanceFocus();
      if (ended) { save(); render(); }
      else updateFocusDisplay();
    }, 1000);
    save(); render();
  }

  function bind() {
    root.addEventListener('click', event => {
      const target = event.target.closest('button');
      if (!target) return;
      if (target.dataset.tab) {
        const nextTab = target.dataset.tab;
        if (state.tab === 'schedule' && nextTab !== 'schedule') { scheduleRefreshGeneration++; closeMyDayAfterScheduleRefresh(); }
        state.tab = nextTab; save(); render();
        if (nextTab === 'schedule') void refreshScheduleFromMyDay();
        return;
      }
      if (target.dataset.todo) { state.todo = target.dataset.todo; save(); render(); return; }
      if (target.dataset.selfSort) { state.selfSort = target.dataset.selfSort; save(); render(); return; }
      if (target.dataset.openMessage) {
        const item = cache.get(target.dataset.openMessage);
        if (item?.row?.isConnected && item.row.dataset.convid === target.dataset.openMessage) item.row.click();
        else location.assign(`/mail/inbox/id/${encodeURIComponent(target.dataset.openMessage)}`);
        return;
      }
      if (target.dataset.removeBlock) { state.localBlocks = state.localBlocks.filter(x => x.id !== target.dataset.removeBlock); save(); render(); return; }
      if (target.dataset.saveKind && pendingBlock) {
        const title = root.querySelector('[data-block-title]')?.value.trim() || 'Time block';
        state.localBlocks.push({ id: `${Date.now()}`, date: todayKey(), title, start: pendingBlock.start, end: pendingBlock.end, kind: target.dataset.saveKind });
        pendingBlock = null; save(); render(); return;
      }
      switch (target.dataset.action) {
        case 'collapse': {
          state.collapsed = !state.collapsed; save(); render();
          if (state.collapsed) { scheduleRefreshGeneration++; closeMyDayAfterScheduleRefresh(); }
          else { mount(); if (state.tab === 'schedule') void refreshScheduleFromMyDay(); }
          break;
        }
        case 'scan':
          if (state.collapsed) { state.collapsed = false; save(); render(); }
          queueScan(true, 0); break;
        case 'todo-top': root.querySelector('[data-flow]')?.scrollTo({top:0,behavior:'smooth'}); break;
        case 'all-day-toggle': state.allDayExpanded = !state.allDayExpanded; save(); render(); break;
        case 'cancel-block': pendingBlock = null; render(); break;
        case 'focus-toggle': focus.running ? (advanceFocus(), focus.running = false, clearInterval(focusTick), save(), render()) : startFocus(); break;
        case 'focus-skip': focus.elapsed = PARTS[focus.part][1] * 60; focus.running = false; focus.finished = true; clearInterval(focusTick); save(); render(); break;
        case 'focus-reset': focus = { part: 0, elapsed: 0, running: false, finished: false, last: 0 }; clearInterval(focusTick); save(); render(); break;
        case 'focus-next': focus = focus.part === PARTS.length - 1 ? { part: 0, elapsed: 0, running: false, finished: false, last: 0 } : { part: focus.part + 1, elapsed: 0, running: false, finished: false, last: 0 }; save(); render(); break;
      }
    });
    root.addEventListener('focusout', event => {
      const title = event.target.closest?.('[data-edit-title]');
      if (!title) { setTimeout(() => { if (renderPending && !interactionActive()) render(); }, 0); return; }
      state.titleEdits[title.dataset.editTitle] = title.textContent.trim() || cache.get(title.dataset.editTitle)?.subject;
      save();
      setTimeout(() => { if (renderPending && !interactionActive()) render(); }, 0);
    });
    root.addEventListener('input', event => {
      if (event.target.matches('[data-block-title]') && pendingBlock) pendingBlock.title = event.target.value;
    });
    root.addEventListener('keydown', event => {
      const title = event.target.closest?.('[data-edit-title]');
      if (title && ['Enter', 'Escape'].includes(event.key)) { event.preventDefault(); title.blur(); }
    });
    root.addEventListener('pointerdown', event => {
      const strip = event.target.closest('[data-schedule-strip]');
      if (strip && event.button === 0) {
        const rect = strip.getBoundingClientRect(), startDay = +strip.dataset.start, endDay = +strip.dataset.end;
        const snap = x => Math.round((startDay + Math.max(0, Math.min(1, (x - rect.left) / rect.width)) * (endDay - startDay)) / 15) * 15;
        const start = snap(event.clientX), selection = strip.querySelector('.eiw-selection');
        strip.setPointerCapture(event.pointerId); selection.hidden = false;
        const draw = x => { const end = snap(x), a = Math.min(start,end), b = Math.min(endDay, Math.max(start,end) + (end === start ? 30 : 0)); selection.style.left = `${(a-startDay)/(endDay-startDay)*100}%`; selection.style.width = `${(b-a)/(endDay-startDay)*100}%`; return [a,b]; };
        let range = draw(event.clientX);
        const move = e => { range = draw(e.clientX); };
        const cleanup = () => { strip.removeEventListener('pointermove', move); strip.removeEventListener('pointerup', up); strip.removeEventListener('pointercancel', cancel); strip.removeEventListener('lostpointercapture', cancel); activeDrag = null; };
        const cancel = () => { cleanup(); selection.hidden = true; if (renderPending) render(); };
        const up = e => { range = draw(e.clientX); cleanup(); pendingBlock = {start:range[0],end:Math.min(endDay,Math.max(range[0]+15,range[1]))}; if (pendingBlock.start >= endDay) pendingBlock.start = endDay - 15; render(); };
        activeDrag = cancel; strip.addEventListener('pointercancel', cancel); strip.addEventListener('lostpointercapture', cancel);
        strip.addEventListener('pointermove',move); strip.addEventListener('pointerup',up); return;
      }
      const grip = event.target.closest('[data-drag-edge]');
      if (!grip || event.button !== 0) return;
      const card = grip.closest('.eiw-card'), id = card.dataset.messageId;
      grip.setPointerCapture(event.pointerId); card.classList.add('dragging');
      const move = e => {
        const over = document.elementFromPoint(e.clientX,e.clientY)?.closest('.eiw-card');
        if (!over || over === card) return;
        const rank = new Map(state.selfOrder.map((id, i) => [id, i]));
        const ids = todoItems('self').map(x=>x.id).sort((a,b) => (rank.get(a) ?? Infinity) - (rank.get(b) ?? Infinity));
        const from=ids.indexOf(id), to=ids.indexOf(over.dataset.messageId); if(from<0||to<0)return;
        state.selfOrder=reorderIds(ids,id,over.dataset.messageId);
        over.parentElement.insertBefore(card, to>from ? over.nextSibling : over);
      };
      const up = () => { grip.removeEventListener('pointermove',move); grip.removeEventListener('pointerup',up); grip.removeEventListener('pointercancel',up); grip.removeEventListener('lostpointercapture',up); activeDrag = null; card.classList.remove('dragging'); save(); render(); };
      activeDrag = up; grip.addEventListener('pointercancel', up); grip.addEventListener('lostpointercapture', up);
      grip.addEventListener('pointermove',move); grip.addEventListener('pointerup',up);
    });
  }

  const resizeObserver = typeof ResizeObserver === 'function' ? new ResizeObserver(queueGeometry) : null;
  const outsideWidget = node => node instanceof Element && !node.closest(`#${ROOT_ID}`);
  observer = new MutationObserver(mutations => {
    let relevant = false, folderCountChanged = false;
    for (const mutation of mutations) {
      const target = mutation.target.nodeType === Node.TEXT_NODE ? mutation.target.parentElement : mutation.target;
      if (!outsideWidget(target)) continue;
      if (target.closest('[data-app-section="Ribbon"], #OwaTitleBar') ||
          mutation.type === 'attributes' && target.matches('.fui-FluentProvider')) themeDirty = true;
      if (target.closest('[role="treeitem"]') ||
          [...mutation.addedNodes, ...mutation.removedNodes].some(node => node.nodeType === Node.ELEMENT_NODE && (node.matches?.('[role="treeitem"]') || node.querySelector?.('[role="treeitem"]')))) folderCountChanged = true;
      if (target.closest('[data-app-section="MessageList"], [data-app-section="DrawerPane"], #OwaTitleBar, #owa-me-control-container') ||
          [...mutation.addedNodes].some(node => outsideWidget(node) && (node.matches('[data-app-section="MessageList"], #OwaTitleBar') || node.querySelector('[data-app-section="MessageList"], #OwaTitleBar')))) relevant = true;
    }
    // Sidebar mutations take the count-only path when expanded; collapsed skips summary work.
    if (folderCountChanged && !state.collapsed) scheduleSummary();
    if (relevant) scheduleRender();
  });
  observer.observe(document.documentElement, { childList: true, subtree: true, characterData: true, attributes: true,
    attributeFilter: ['aria-label', 'title', 'aria-selected', 'data-convid', 'data-erin-search', 'class'] });
  window.addEventListener('popstate', () => { scanGeneration++; scheduleRender(); });
  window.addEventListener('resize', queueGeometry);
  document.addEventListener('visibilitychange', () => {
    if (document.hidden) { scanGeneration++; activeDrag?.(); advanceFocus(); flushSave(); }
    else { themeDirty = true; const ended = advanceFocus(); if (ended) save(); mount(); if (state.tab === 'focus') render(); }
  });
  window.addEventListener('pagehide', () => { advanceFocus(); flushSave(); });
  // Periodic fallback: when collapsed, skip all background polling; when expanded, keep
  // the top-bar unread summary synced with Outlook's folder tree and refresh time indicators.
  setInterval(() => {
    if (document.hidden || scanning || state.collapsed) return;
    const now = new Date();
    const today = dateKey(now);
    const minute = `${today}:${now.getHours()}:${now.getMinutes()}`;
    const dayChanged = lastDayKey !== '' && today !== lastDayKey;
    lastDayKey = today;
    if (!root?.isConnected || Date.now() - lastMountAt >= 15000) mount();
    else updateSummary();
    if (minute !== lastMinute) {
      lastMinute = minute;
      state.localBlocks = state.localBlocks.filter(x => x.date >= today);
      if (state.tab === 'schedule' || (dayChanged && ['timeline', 'todo'].includes(state.tab))) render();
    }
  }, 5000);
  mount();
})();

