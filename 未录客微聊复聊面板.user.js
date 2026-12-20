// ==UserScript==
// @name         未录客微聊复聊面板
// @namespace    ke.im.rechat
// @version      0.10.0
// @description  在 im.ke.com 上就地拉取未录客清单，勾选客户后批量发送房源卡片与文案。发送默认关闭，需手动打开。
// @author       有你真好
// @match        https://im.ke.com/
// @run-at       document-idle
// @grant        none
// @updateURL    https://cdn.jsdelivr.net/gh/m16yjq/script@main/未录客微聊复聊面板.user.js
// @downloadURL  https://cdn.jsdelivr.net/gh/m16yjq/script@main/未录客微聊复聊面板.user.js
// ==/UserScript==

/* 许可证与边界
 * - 凭证（im_ke_token）只在 im.ke.com 同域由浏览器 cookie 直接提供，脚本不落盘、不外发。
 * - 每次发送前必须人工点一次确认；不会自动重试失败消息。
 * - 签名用的 MD5 已内置，不依赖外部网络。
 * - 批量上限可调（默认 200 人，可在面板里改），同一客户同一房源 7 天内重复拦截。
 */

(function () {
  'use strict';

  var CFG = {
    APPID: 'IM_EXT_PC_20210615',
    APPKEY: '1e2150996845481a8368e3680b29e909',
    PROTO: '1.1',
    API: 'https://imapi.lianjia.com',
    BATCH_MAX: 200,        // 单批默认上限；面板里可改（20~2000）
    REPEAT_DAYS: 7,
    STORE_KEY: 'im_rechat_ledger_v1',
    PREF_KEY: 'im_rechat_prefs_v1'
  };

  // 读一次用户偏好（面板尺寸、批量上限、筛选条件），存本浏览器
  function prefs() {
    var d = { batchMax: CFG.BATCH_MAX, city: '' };
    try {
      var s = JSON.parse(localStorage.getItem(CFG.PREF_KEY) || '{}');
      if (s && typeof s === 'object') {
        if (isFinite(Number(s.batchMax)) && Number(s.batchMax) > 0) d.batchMax = Number(s.batchMax);
        if (s.city) d.city = String(s.city);
      }
    } catch (e) {}
    return d;
  }
  function savePrefs(p) {
    try {
      var cur = prefs();
      for (var k in p) if (Object.prototype.hasOwnProperty.call(p, k)) cur[k] = p[k];
      localStorage.setItem(CFG.PREF_KEY, JSON.stringify(cur));
    } catch (e) {}
  }

  // ---------------------------------------------------------------- 工具
  // 城市代码表：卡片跳转链接要用 <城市>.ke.com
  var CITY_CODES = ['sh', 'bj', 'gz', 'sz', 'cd', 'hz', 'nj', 'wh', 'xa', 'su', 'tj', 'cq',
    'cs', 'qd', 'zz', 'hf', 'jn', 'xm', 'fz', 'nc', 'zzu', 'hf2', 'yt', 'wx', 'nb', 'zzs'];

  function cookie(name) {
    var m = document.cookie.match(new RegExp('(?:^|; )' + name + '=([^;]*)'));
    return m ? m[1] : '';
  }

  // 取登录 token。
  // im_ke_token 是贝壳登录后由服务器写在「使用者自己浏览器」里的 cookie，
  // 每次调用现场读取，所以换经纪人登录后读到的就是他的 token，脚本里没有任何写死的账号。
  //
  // 注意取值顺序：document.cookie 里的值是百分号编码的（逗号会变成 %2C），
  // 所以要「先按字面逗号切分、再解码」，反过来会把 token 切短导致签名不对。
  function authToken() {
    var raw = cookie('im_ke_token');
    if (!raw) return '';
    var parts = raw.split(',');
    var t = parts[0];
    try { t = decodeURIComponent(t); } catch (e) { /* 保持原样 */ }
    return t.trim();
  }

  // 登录经纪人自己的 UCID，用来确认「面板看到的是谁的数据」。
  function myUcid() {
    var raw = cookie('im_ke_ucid');
    if (!raw) return '';
    try { return decodeURIComponent(raw).trim(); } catch (e) { return raw.trim(); }
  }
  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c];
    });
  }
  function fmt(ms) {
    if (!ms) return '';
    var d = new Date(Number(ms));
    var p = function (n) { return n < 10 ? '0' + n : '' + n; };
    return d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate()) +
      ' ' + p(d.getHours()) + ':' + p(d.getMinutes());
  }

  // ---------------------------------------------------------------- 签名
  // 内置 MD5（RFC 1321 标准实现），不依赖任何外部 CDN。
  // 早期版本从 cdnjs 动态加载 crypto-js，公司网络常访问不到该域名，
  // 会导致整条发送链在「加载加密库」这一步就断掉。
  function md5(str) {
    // 转为 UTF-8 字节
    function utf8(s) {
      var out = [], i, c;
      s = String(s);
      for (i = 0; i < s.length; i++) {
        c = s.charCodeAt(i);
        if (c < 0x80) out.push(c);
        else if (c < 0x800) out.push(0xc0 | (c >> 6), 0x80 | (c & 63));
        else if (c < 0xd800 || c >= 0xe000) out.push(0xe0 | (c >> 12), 0x80 | ((c >> 6) & 63), 0x80 | (c & 63));
        else {
          // 代理对
          i++;
          c = 0x10000 + (((c & 0x3ff) << 10) | (s.charCodeAt(i) & 0x3ff));
          out.push(0xf0 | (c >> 18), 0x80 | ((c >> 12) & 63), 0x80 | ((c >> 6) & 63), 0x80 | (c & 63));
        }
      }
      return out;
    }
    var A = 0x67452301, B = 0xefcdab89, C = 0x98badcfe, D = 0x10325476;
    var S = [7,12,17,22, 7,12,17,22, 7,12,17,22, 7,12,17,22,
             5,9,14,20, 5,9,14,20, 5,9,14,20, 5,9,14,20,
             4,11,16,23, 4,11,16,23, 4,11,16,23, 4,11,16,23,
             6,10,15,21, 6,10,15,21, 6,10,15,21, 6,10,15,21];
    var K = [];
    for (var i = 0; i < 64; i++) K[i] = Math.floor(Math.abs(Math.sin(i + 1)) * 4294967296) | 0;

    var msg = utf8(str);
    var n = msg.length;
    msg.push(0x80);
    while (msg.length % 64 !== 56) msg.push(0);
    // 长度（比特），小端 64 位
    var bitLen = n * 8;
    var lo = bitLen >>> 0, hi = Math.floor(bitLen / 4294967296) >>> 0;
    msg.push(lo & 255, (lo >>> 8) & 255, (lo >>> 16) & 255, (lo >>> 24) & 255);
    msg.push(hi & 255, (hi >>> 8) & 255, (hi >>> 16) & 255, (hi >>> 24) & 255);

    var M = new Array(16);
    for (var off = 0; off < msg.length; off += 64) {
      for (var j = 0; j < 16; j++) {
        M[j] = msg[off + j * 4] | (msg[off + j * 4 + 1] << 8) | (msg[off + j * 4 + 2] << 16) | (msg[off + j * 4 + 3] << 24);
      }
      var a = A, b = B, c = C, d = D, f, g, tmp;
      for (var k = 0; k < 64; k++) {
        if (k < 16) { f = (b & c) | (~b & d); g = k; }
        else if (k < 32) { f = (d & b) | (~d & c); g = (5 * k + 1) % 16; }
        else if (k < 48) { f = b ^ c ^ d; g = (3 * k + 5) % 16; }
        else { f = c ^ (b | ~d); g = (7 * k) % 16; }
        tmp = d; d = c; c = b;
        b = (b + rotl((a + f + K[k] + M[g]) | 0, S[k])) | 0;
        a = tmp;
      }
      A = (A + a) | 0; B = (B + b) | 0; C = (C + c) | 0; D = (D + d) | 0;
    }
    function rotl(x, n) { return (x << n) | (x >>> (32 - n)); }
    function hexLE(x) {
      var s = '';
      for (var q = 0; q < 4; q++) {
        var b2 = (x >>> (q * 8)) & 255;
        s += (b2 < 16 ? '0' : '') + b2.toString(16);
      }
      return s;
    }
    return hexLE(A) + hexLE(B) + hexLE(C) + hexLE(D);
  }

  function loadCrypto() {
    // 不需要外部库；保留这个函数是为了不改动调用点
    return Promise.resolve();
  }

  function sign(token, params) {
    var hdr = {
      'Lianjia-Access-Token': token,
      'Lianjia-Device-Id': token,
      'Lianjia-Im-Timestamp': String(Date.now()),
      'Lianjia-Im-Protocal-Version': CFG.PROTO,
      'Lianjia-App-Id': CFG.APPID
    };
    var src = {};
    for (var k in hdr) src[k] = hdr[k];
    for (var p in params) src[p] = String(params[p]);
    var str = Object.keys(src).sort().map(function (k) { return k + '=' + src[k]; }).join('&');
    hdr['Lianjia-Im-Signature'] = md5(str + CFG.APPKEY);
    return hdr;
  }

  // 参数编码：URLSearchParams 会把空格编成 '+'，部分服务端不按 '+'还原空格。
  // 改成 %20 更稳；签名用的是编码前的原值（见 sign），不受影响。
  function encodeParams(params) {
    var out = [];
    for (var k in params) {
      if (!Object.prototype.hasOwnProperty.call(params, k)) continue;
      out.push(encodeURIComponent(k) + '=' + encodeURIComponent(String(params[k])));
    }
    return out.join('&');
  }

  function call(path, params, method) {
    var token = authToken();
    if (!token) return Promise.reject(new Error('未登录：请先在本页登录 im.ke.com'));
    params = params || {};
    method = method || 'GET';
    var url = CFG.API + path + '?' + encodeParams(params);
    return fetch(url, {
      method: method,
      credentials: 'include',
      headers: sign(token, params)
    }).then(function (r) {
      return r.json().catch(function () {
        throw new Error('接口返回的不是 JSON（HTTP ' + r.status + '），可能是签名或登录态失效');
      });
    }).then(function (j) {
      // 登录令牌缺失/失效：明确说「重新登录」，别让人以为是脚本坏了
      if (j && (j.errno === 41114 || j.errno === 41211)) {
        var e = new Error('登录态已失效（errno ' + j.errno + '）：请在 im.ke.com 重新登录后刷新页面');
        e.authFail = true;
        throw e;
      }
      return j;
    });
  }

  // ---------------------------------------------------------------- 台账
  function ledger() {
    try { return JSON.parse(localStorage.getItem(CFG.STORE_KEY) || '[]'); } catch (e) { return []; }
  }
  function ledgerAdd(row) {
    var l = ledger();
    l.push(row);
    localStorage.setItem(CFG.STORE_KEY, JSON.stringify(l.slice(-3000)));
  }
  function recentSame(custUcid, houseCode) {
    var since = Date.now() - CFG.REPEAT_DAYS * 864e5;
    return ledger().some(function (r) {
      return r.ok && r.custUcid === custUcid && r.houseCode === houseCode && r.ts > since;
    });
  }

  // ---------------------------------------------------------------- 面板骨架
  var ui = null;
  var state = { convs: [], scanning: false, abort: false, selected: {}, sending: false,
    house: null, copy: '', parsing: false, copyEdited: false, keepFields: true,
    filterKw: '',
    // 筛选：进线时间 / 最后联系时间的起止（'YYYY-MM-DD'，空串表示不限）
    firstFrom: '', firstTo: '', lastFrom: '', lastTo: '',
    // 标签筛选：'any' 不限 | 'yes' 只看有 | 'no' 只看没有
    //   sticky = 置顶，mute = 免打扰，sent = 已发
    tagSticky: 'any', tagMute: 'any', tagSent: 'any',
    // 排序：last（最后联系）| first（进线时间）
    sortBy: 'last',
    batchMax: prefs().batchMax,
    // 已发送但还没清空的会话，标灰提示
    sentIds: {} };

  function mount() {
    // 幂等：DOM 已在（比如脚本被重复注入，或页面局部重绘后残留），
    // 这时只补上 ui 引用，不要重建面板以免打断用户正在填的内容。
    var exist = document.getElementById('im-rechat-root');
    if (exist && ui && ui.root === exist) return exist;
    if (exist && !ui) {
      ui = {
        root: exist,
        launcher: exist.querySelector('.ir-launcher'),
        panel: exist.querySelector('.ir-panel'),
        body: exist.querySelector('.ir-body'),
        status: exist.querySelector('.ir-status'),
        log: exist.querySelector('.ir-log')
      };
      if (!ui.launcher) { exist.remove(); ui = null; }
      else return exist;
    }
    if (exist) exist.remove();
    var root = document.createElement('div');
    root.id = 'im-rechat-root';
    root.innerHTML = shellHTML();
    document.body.appendChild(root);
    ui = {
      root: root,
      launcher: root.querySelector('.ir-launcher'),
      panel: root.querySelector('.ir-panel'),
      body: root.querySelector('.ir-body'),
      status: root.querySelector('.ir-status'),
      log: root.querySelector('.ir-log')
    };
    ui.launcher.addEventListener('click', function () { togglePanel(true); });
    root.querySelector('.ir-close').addEventListener('click', function () { togglePanel(false); });
    bindStyle();
    return root;
  }

  function togglePanel(open) {
    ui.panel.classList.toggle('ir-open', !!open);
    ui.launcher.classList.toggle('ir-hidden', !!open);
  }

  // ---------------------------------------------------------------- 时间工具
  // 把各种可能的时间写法统一成毫秒时间戳；解析不出来返回 0
  function toMs(v) {
    if (v == null || v === '') return 0;
    if (typeof v === 'number') {
      if (!isFinite(v) || v <= 0) return 0;
      // 秒级时间戳（10 位）补成毫秒
      return v < 1e11 ? Math.round(v * 1000) : Math.round(v);
    }
    var s = String(v).trim();
    if (/^\d+$/.test(s)) return toMs(Number(s));
    // 'YYYY-MM-DD HH:mm:ss' 在部分浏览器里解析不稳，先补成 ISO 形式
    s = s.replace(/^(\d{4}-\d{2}-\d{2})[ T]/, '$1T');
    var t = Date.parse(s);
    return isFinite(t) ? t : 0;
  }

  // 会话详情里「进线时间」可能叫这些名字，取第一个能解析的
  var FIRST_KEYS = ['ctime', 'create_time', 'createTime', 'conv_create_time', 'convCreateTime',
    'start_time', 'startTime', 'first_msg_time', 'firstMsgTime', 'first_time', 'firstTime'];

  function pickFirstTime(d) {
    if (!d) return 0;
    for (var i = 0; i < FIRST_KEYS.length; i++) {
      var t = toMs(d[FIRST_KEYS[i]]);
      if (t) return t;
    }
    // 有的版本把它放在 conv 子对象里
    var cv = d.conv || d.conversation;
    if (cv) {
      for (var j = 0; j < FIRST_KEYS.length; j++) {
        var t2 = toMs(cv[FIRST_KEYS[j]]);
        if (t2) return t2;
      }
    }
    return 0;
  }

  // 'YYYY-MM-DD' → 当日 0 点毫秒；用于筛选下界
  function dayStart(str) {
    if (!str) return 0;
    var m = String(str).match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (!m) return 0;
    return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 0, 0, 0, 0).getTime();
  }
  // 'YYYY-MM-DD' → 当日 23:59:59.999 毫秒；用于筛选上界
  function dayEnd(str) {
    if (!str) return 0;
    var m = String(str).match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (!m) return 0;
    return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 23, 59, 59, 999).getTime();
  }
  function todayStr(offsetDays) {
    var d = new Date(Date.now() + (offsetDays || 0) * 864e5);
    var p = function (n) { return n < 10 ? '0' + n : '' + n; };
    return d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate());
  }

  // 按当前筛选条件过滤 + 排序，渲染和计数共用这一份，避免两处口径不一致
  function visibleRows() {
    var kw = (state.filterKw || '').trim().toLowerCase();
    var fFrom = dayStart(state.firstFrom), fTo = dayEnd(state.firstTo);
    var lFrom = dayStart(state.lastFrom), lTo = dayEnd(state.lastTo);
    var rows = state.convs.filter(function (c) {
      if (kw) {
        var hay = (String(c.name || '') + ' ' + String(c.custUcid || '')).toLowerCase();
        if (hay.indexOf(kw) < 0) return false;
      }
      // 进线时间：设了范围就必须有进线时间且在范围内；没有进线时间的只在未设范围时显示
      if (fFrom || fTo) {
        if (!c.first) return false;
        if (fFrom && c.first < fFrom) return false;
        if (fTo && c.first > fTo) return false;
      }
      if (lFrom || lTo) {
        if (!c.last) return false;
        if (lFrom && c.last < lFrom) return false;
        if (lTo && c.last > lTo) return false;
      }
      // 标签筛选：置顶 / 免打扰 / 近7天，各三选一（不限 / 有 / 没有）
      if (!tagPass(state.tagSticky, !!c.sticky)) return false;
      if (!tagPass(state.tagMute, !!c.mute)) return false;
      if (!tagPass(state.tagSent, isRecent(c))) return false;
      return true;
    });
    var byTime = state.sortBy === 'first'
      ? function (a, b) { return (b.first || 0) - (a.first || 0); }
      : function (a, b) { return (b.last || 0) - (a.last || 0); };
    rows.sort(byTime);
    return rows;
  }

  // 标签筛选判据：'any' 不限；'yes' 只看有；'no' 只看没有
  function tagPass(mode, has) {
    if (mode === 'yes') return has;
    if (mode === 'no') return !has;
    return true;
  }

  // 近 7 天内有过消息往来（最后联系在 7 天内）。没有最后联系时间的不算。
  function isRecent(c) {
    return !!(c && c.last && (Date.now() - c.last) <= 7 * 864e5);
  }

  function selCount() {
    return Object.keys(state.selected).filter(function (k) { return state.selected[k]; }).length;
  }

  // ---------------------------------------------------------------- 扫描
  // 扫描一定会跑完整个会话集合，不做截断：
  //   - 「只扫出 20 个」最常见的三种原因，日志里都会分别写清楚：
  //     (1) 账号下能拿到的会话本身就只有这么多
  //     (2) 请求失败/被限流，被静默跳过
  //     (3) 扫到了但被时间或备注筛选挡住了
  function scan(limit) {
    // 扫描前重新读一次登录身份：换账号后不刷新页面也能拿到新身份
    var who = refreshIdentity();
    state.convs = [];
    state.selected = {};
    state.sentIds = {};
    state.scanning = true;
    state.abort = false;
    state.scanStat = { total: 0, done: 0, failed: 0, notMember: 0, errnos: {} };
    // 置顶/免打扰标记每次重扫都重新取，别留着上一轮的
    state.stickyIds = {};
    state.muteIds = {};
    // 重新扫描时清掉上次遗留的筛选条件：
    // 否则新扫出来的客户会被旧的时间/备注条件挡住，看起来像「只扫出几个」
    state.filterKw = '';
    state.firstFrom = ''; state.firstTo = '';
    state.lastFrom = ''; state.lastTo = '';
    state.tagSticky = 'any'; state.tagMute = 'any'; state.tagSent = 'any';
    render();
    loadCrypto()
      .then(function () {
        // 现场再取一次 token，不复用任何缓存
        if (!authToken()) throw new Error('未登录：请先在本页登录 im.ke.com');
        setStatus('正在获取会话集合（当前身份 ' + (who || '未知') + '）…');
        return fetchConvIds();
      })
      .then(function (ids) {
        // 微聊左侧那套分类：页面本身不显示，但接口能用。拿来做对照（服务端认为有多少未录客）
        return fetchCategories().then(function () { return ids; }, function () { return ids; });
      })
      .then(function (ids) {
        if (!ids.length) throw new Error('没有拿到任何会话，可能登录态已失效');
        var total = limit ? Math.min(limit, ids.length) : ids.length;
        state.scanStat.total = total;
        // 列表接口自带标签的那批直接落库，剩下的才需要逐个问详情
        var rows = state.scanStat.pagedRows || [];
        var withLabel = {};
        rows.forEach(function (r) {
          if (!r.labels || !r.labels.length) return;
          withLabel[r.convId] = r;
        });
        var picked = ids.slice(0, total);
        var direct = 0;
        picked.forEach(function (id) {
          var r = withLabel[id];
          if (!r) return;
          if (!isUnrecorded(r.labels)) return;
          var fl = flagsOf(r.convId);
          state.convs.push({
            convId: r.convId, custUcid: r.custUcid, name: r.name,
            last: r.last, first: r.first, unread: r.unread,
            sticky: fl.sticky, mute: fl.mute
          });
          direct++;
        });
        var need = picked.filter(function (id) { return !withLabel[id]; });
        state.scanStat.direct = direct;
        state.scanStat.need = need.length;
        if (!need.length) {
          setStatus('扫描完成：会话 ' + total + ' 个，命中未录客 ' + state.convs.length +
            ' 个（全部来自列表自带标签，未逐条请求）');
          render();
          return;
        }
        state.scanStat.walked = need.length;
        setStatus('会话 ' + total + ' 个：' + direct + ' 个按标签直接判定，剩余 ' +
          need.length + ' 个需要逐条确认…');
        return walk(need);
      })
      .catch(function (e) {
        state.scanErr = e;
        setStatus('扫描失败：' + e.message, true);
        // 把每一页的原始回应也摆出来，截图就能定位是接口问题还是登录问题
        var box = ui && ui.root ? ui.root.querySelector('.ir-src') : null;
        if (box) {
          var dg = state.convDiag || [];
          var parts = [];
          if (dg.length) parts.push('会话列表 ' + dg.map(function (x) {
            return 'offset=' + x.offset + ' errno=' + x.errno + ' total=' + x.total +
              ' list=' + x.n + ' 字段[' + x.keys + ']';
          }).join(' ｜ '));
          if (state.scanStat && state.scanStat.pagedFailed) parts.push('会话列表补充来源 ' + state.scanStat.pagedFailed);
          box.textContent = parts.length ? '接口回声：' + parts.join(' ／ ') : '';
        }
      })
      .then(function () {
        state.scanning = false;
        // 登录态失效：明确提示重新登录
        if (state.authFail) {
          state.authFail = false;
          state.scanErr = null;
          setStatus('登录态已失效：请在 im.ke.com 重新登录后刷新页面（当前身份 ' + (refreshIdentity() || '未知') + '）', true);
          render();
          return;
        }
        // 扫描失败时不要用「扫描完成」覆盖掉失败原因
        if (state.scanErr) {
          state.scanErr = null;
          render();
          return;
        }
        var s = state.scanStat;
        // 用户中途点了「停止」：如实说停在哪，别报成「扫描完成」
        if (state.abort && !state.authFail) {
          // 停止时还有几个请求在飞，等它们落地再报数，否则数字会前后不一致
          setTimeout(function () {
            setStatus('已停止：检查了 ' + state.scanStat.done + ' / ' + state.scanStat.total +
              ' 个会话，命中未录客 ' + state.convs.length + ' 个（结果已保留，可直接用）');
            render();
          }, 800);
          render();
          return;
        }
        var extra = '';
        // 清单里混着大量不属于本账号的会话 ID（服务端返回 42006「用户不是该会话的成员」）。
        // 这不是漏扫，那些 ID 本来就不是当前经纪人的客户，如实说明即可。
        if (s.notMember) {
          extra += '；清单里另有 ' + s.notMember + ' 个会话 ID 不属于当前账号（本来就不是本号的客户，已跳过）';
        }
        if (s.failed) {
          var codes = Object.keys(s.errnos).map(function (k) { return k + '×' + s.errnos[k]; }).join('、');
          extra += '；其中 ' + s.failed + ' 个没取到（' + codes + '），这些客户可能没被扫出来';
        }
        // 如果扫到了但被筛选挡住看不见，明确说出来，免得误以为没扫到
        var hidden = state.convs.length - visibleRows().length;
        if (hidden > 0) extra += '；另有 ' + hidden + ' 个被当前的时间/备注/标签筛选挡住，清空筛选就能看到';
        setStatus('扫描完成：会话 ' + s.total + ' 个，命中未录客 ' + state.convs.length + ' 个' + extra);
        // 会话来源单独标一行，方便判断「扫得少」是接口问题还是账号本身就没多少会话
        render();
        var src = ui && ui.root ? ui.root.querySelector('.ir-src') : null;
        if (src) {
          var byLabel = s.direct || 0;
          // 详情请求里，属于本账号的 = 走过的 - 取失败的 - 不是成员的
          var byDetail = Math.max((s.walked || 0) - (s.failed || 0) - (s.notMember || 0), 0);
          src.textContent = '本次检查会话 ' + s.total + ' 个：其中 ' + byLabel + ' 个按列表自带标签判定，' +
            '另请求详情确认 ' + byDetail + ' 个' +
            (s.notMember ? '，跳过非本人会话 ' + s.notMember + ' 个' : '') +
            '　｜ 来源：置顶 ' + (s.stickytopCount || 0) + ' + 免打扰 ' + (s.nodisturbCount || 0) +
            ' + 全量列表 ' + (s.pagedCount || 0) +
            (s.pagedFailed ? '（全量列表不可用：' + s.pagedFailed + '）' : '');
          src.title = '会话来自 /conv/config/list 的置顶+免打扰清单；服务端返回 42006「不是该会话的成员」的会话 ID 已跳过，不是漏扫';
        }
        // 微聊左侧那套分类：页面不显示，这里列出来，并和服务端给的计数对照
        var catBox = ui && ui.root ? ui.root.querySelector('.ir-cats') : null;
        if (catBox) {
          var cats = s.cats || [];
          if (!cats.length) {
            catBox.textContent = '';
          } else {
            var mine = state.convs.length;
            var srv = null;
            cats.forEach(function (c) {
              if (!srv && c.label.indexOf('未录客') >= 0 && c.count != null) srv = c.count;
            });
            catBox.textContent = '分类：' + cats.map(function (c) {
              return c.label + (c.count == null ? '' : '(' + c.count + ')');
            }).join(' · ') + (srv == null ? '' : '　｜ 未录客：服务端 ' + srv + ' 个 / 本次命中 ' + mine + ' 个' +
              (srv > mine ? '（差 ' + (srv - mine) + ' 个，可能有会话没被取到）' : (srv === mine ? '（一致）' : '')));
            catBox.title = '这些是微聊左侧「客户」下应有的分类（页面本身不显示），数值是服务端给的会话计数';
          }
        }
      });
  }

  // 会话集合的来源：主用 /conv/config/list 的 nodisturb + stickytop（0.3.1 实测可用的链路），
  // 再用 /user/conv/list 分页补齐。
  // 注意：这个页面本身不显示任何内容，脚本只借它读登录 cookie。
  // 所以不能靠「页面左侧会话列表」判断有没有数据，也不能因为页面是空的就认为接口拿不到。
  // 不同经纪人的置顶/免打扰数量差别很大，换成另一个账号就只能扫出十几个，
  // 这才是「同事那边只扫出 20 个」的真正原因，跟扫码逻辑无关。
  var CONV_PAGE = 100;
  var CONV_MAX_PAGE = 200;   // 兜底上限 2 万条，防止分页异常时死循环
  // 严格按 0.3.1（可用版本）的取法：只认 data.nodisturb 和 data.stickytop 两个数组。
  // 不要去递归整个 data——里面还有封团组、置顶公众号等字段，混进来会把 id 搞乱。
  function grab(r) {
    if (!r || r.errno !== 0 || !r.data) return null;
    var d = r.data;
    var ids = [];
    var one = function (arr) {
      var out = [];
      (arr || []).forEach(function (x) {
        var id = (x && typeof x === 'object') ? (x.conv_id || x.convId || x.id) : x;
        if (id == null) return;
        id = String(id);
        if (out.indexOf(id) < 0) out.push(id);
      });
      return out;
    };
    var nd = one(d.nodisturb);
    var st = one(d.stickytop);
    // 分别记数：这两个清单只覆盖「设过免打扰」和「置顶过」的会话，
    // 没置顶的同事就只靠它们会拿到很少——这不代表他名下客户少。
    state.scanStat.nodisturbCount = nd.length;
    state.scanStat.stickytopCount = st.length;
    // 记下这两张清单的成员，用来给客户行打【置顶】【免打扰】标签
    state.stickyIds = {};
    state.muteIds = {};
    st.forEach(function (id) { state.stickyIds[id] = 1; });
    nd.forEach(function (id) { state.muteIds[id] = 1; });
    nd.concat(st).forEach(function (id) {
      if (ids.indexOf(id) < 0) ids.push(id);
    });
    return ids;
  }

  // 某个会话是不是被置顶了 / 设了免打扰。
  // 走会话列表（/user/conv/list）补齐来的会话不在 config/list 的两张清单里，
  // 那就没有置顶/免打扰状态——这是接口给的信息，不是漏判。
  function flagsOf(convId) {
    var id = String(convId);
    return {
      sticky: !!(state.stickyIds && state.stickyIds[id]),
      mute: !!(state.muteIds && state.muteIds[id])
    };
  }

  function fetchConvIds() {
    // 主链路：/conv/config/list 的 nodisturb + stickytop。
    // 官方导出技能（ke-im-unrecorded）实测：这是「唯一能拿到完整会话集合的入口」。
    // 这个页面本身不显示内容，脚本只借用它读登录 cookie，所以不能依赖页面里的会话列表。
    return call('/conv/config/list', { t: Date.now() })
      .then(function (r) {
        if (r.errno !== 0) throw new Error(r.error || ('errno=' + r.errno));
        var base = grab(r) || [];
        base = base.map(String);
        state.scanStat.convTotal = base.length;
        if (base.length) {
          // 清单有数据就不用再试 /user/conv/list 了：
          // 实测不少账号下它 total_count 恒为 0（会话列表按城市路由），白跑一次纯浪费。
          state.scanStat.pagedCount = 0;
          return base;
        }
        // 清单是空的（少见），再退一步试会话列表
        return fetchConvIdsPaged().then(function (more) {
          state.scanStat.pagedCount = (more || []).length;
          return more && more.length ? more : base;
        }, function () {
          return base;
        });
      });
  }

  // 会话列表（/user/conv/list）每一条本身就带着标签和基本信息，
  // 直接用它判断「是不是未录客」，可以完全省掉逐个 /conv/detail/fetch——
  // 这就是取数慢的根源：1000 多个会话就要 1000 多次请求。
  //
  // 标签来源（前端包实测）：convObj.categories 是 JSON 串，里面 default_label
  // 是「客户」「重要」这类分组名，多个值用 || 分隔。
  function labelsOf(x) {
    var out = [];
    var raw = x && x.categories;
    if (!raw) return out;
    var obj = raw;
    if (typeof raw === 'string') {
      try { obj = JSON.parse(raw); } catch (e) { return String(raw).split('||'); }
    }
    if (obj && typeof obj === 'object') {
      var v = obj.default_label;
      if (Array.isArray(v)) out = v.map(String);
      else if (typeof v === 'string') out = v.split('||');
    }
    return out.map(function (s) { return String(s).trim(); }).filter(Boolean);
  }

  // 判定「未录客」：0.3.1 用的是 default_label 里包含「未录客」三个字，这里保持一致
  function isUnrecorded(labels) {
    if (!labels) return false;
    if (typeof labels === 'string') return labels.indexOf('未录客') >= 0;
    for (var i = 0; i < labels.length; i++) {
      if (String(labels[i]).indexOf('未录客') >= 0) return true;
    }
    return false;
  }

  function convFromListRow(x) {
    if (!x) return null;
    var id = x.conv_id;
    if (id == null) return null;
    var peer = x.peer || {};
    return {
      convId: String(id),
      custUcid: String(peer.ucid || ''),
      name: peer.remark || x.conv_title || peer.name || '',
      last: x.mtime || x.latest_msg_time || 0,
      first: pickFirstTime(x),
      unread: x.unread_msg_count || 0,
      labels: labelsOf(x),
      fromList: true
    };
  }

  // 微聊左侧「客户 / 重要 / 同事 / 未录客」那套二级菜单，数据来自
// GET /conv/categories/list?ucid=<本人UCID>。
// 返回 data.categories[]，其中 field === 'default_label' 的一项的 options 就是菜单项
// （value 是命令名，label 是显示文字，可能有 second_options 二级）。
// 前端拿不到这个接口时菜单会整个空着——所以这里自己调，把分类和计数拿到面板上。
  function fetchCategories() {
    var ucid = myUcid();
    if (!ucid) return Promise.reject(new Error('没有登录身份'));
    return call('/conv/categories/list', { ucid: ucid }).then(function (r) {
      if (r.errno !== 0 || !r.data) throw new Error(r.error || ('errno=' + r.errno));
      var cats = r.data.categories || [];
      var main = null;
      for (var i = 0; i < cats.length; i++) {
        if (cats[i] && cats[i].field === 'default_label') { main = cats[i]; break; }
      }
      if (!main) { state.scanStat.cats = []; return []; }
      var opts = (main.options || []).filter(function (o) { return o && o.label !== '全部'; });
      state.scanStat.cats = opts.map(function (o) {
        return {
          label: String(o.label || ''),
          value: String(o.value || ''),
          count: (typeof o.count === 'number' ? o.count : (o.num != null ? Number(o.num) : null)),
          sub: (o.second_options || []).map(function (s) { return String(s && s.label || ''); })
        };
      });
      return state.scanStat.cats;
    });
  }

  function fetchConvIdsPaged() {
    var ids = [];
    var rows = [];
    var seen = {};
    var totalCount = -1;
    var page = 0;
    function onePage(offset) {
      return call('/user/conv/list', { offset: offset, limit: CONV_PAGE })
        .then(function (r) {
          // 诊断用：把每次的真实回应留一份，出错时直接显示，免得只能看到「空」
          (state.convDiag = state.convDiag || []).push({
            offset: offset, errno: r.errno,
            total: r.data && r.data.total_count,
            n: r.data && Array.isArray(r.data.list) ? r.data.list.length : -1,
            keys: r.data && typeof r.data === 'object' ? Object.keys(r.data).join('/') : String(r.data)
          });
          if (r.errno !== 0) {
            var e1 = new Error(r.error || ('errno=' + r.errno));
            // 登录失效不兜底：换成旧接口一样是失效的
            if (r.errno === 41114 || r.errno === 41211) e1.authFail = true;
            throw e1;
          }
          var d = r.data || {};
          if (typeof d.total_count === 'number') totalCount = d.total_count;
          var list = Array.isArray(d.list) ? d.list : [];
          // 服务端说还有 N 个会话，却一条都不给：明确报出来，别当成「没有客户」
          if (offset === 0 && !list.length && totalCount > 0) {
            var e2 = new Error('接口返回 total_count=' + totalCount + ' 但列表为空');
            throw e2;
          }
          list.forEach(function (x) {
            if (!x) return;
            // 只收单聊（conv_type=1）：群聊和公众号不是客户
            if (x.conv_type != null && Number(x.conv_type) !== 1) return;
            var id = x.conv_id;
            if (id == null) return;
            id = String(id);
            if (seen[id]) return;
            seen[id] = 1;
            var rec = convFromListRow(x);
            if (rec) rows.push(rec);
            ids.push(id);
          });
          return list.length;
        });
    }
    function loop(offset) {
      if (page++ > CONV_MAX_PAGE) return Promise.resolve();
      return onePage(offset).then(function (got) {
        if (got < CONV_PAGE) return;                       // 最后一页
        if (totalCount >= 0 && ids.length >= totalCount) return;
        setStatus('已取到 ' + ids.length + ' 个会话' +
          (totalCount >= 0 ? ' / 共 ' + totalCount + ' 个' : '') + '，继续…');
        return loop(offset + CONV_PAGE);
      });
    }
    page = 0;
    state.convDiag = [];
    return loop(0).then(function () {
      state.scanStat.pagedRows = rows;
      return ids;
    }).catch(function (e) {
      // 登录态失效就别兜底了，直接往上抛
      if (e && e.authFail) throw e;
      // 这只是补充来源，拿不到就算了，主链路（nodisturb+stickytop）已经覆盖
      state.scanStat.pagedFailed = e.message;
      return [];
    });
  }

  // errno 42006 = 「用户不是该会话的成员」。
  // 这是正常的过滤信号，不是故障：置顶/免打扰清单里混着大量不属于本账号的会话 ID
  // （实测 1000+ 个 ID 跑下来约 2/3 是这种噪音）。这类会话重试也没用，直接跳过。
  var ERRNO_NOT_MEMBER = 42006;

  function walk(ids) {
    var done = 0, idx = 0;
    // 官方导出脚本同款并发（12 路）；42006 直接跳过不重试
    var CONC = 12;
    var MAX_RETRY = 2;
    return new Promise(function (resolve) {
      function finishOne() {
        done++;
        state.scanStat.done = done;
        if (done % 20 === 0) {
          setStatus('已检测 ' + done + ' / ' + ids.length +
            '，命中未录客 ' + state.convs.length + ' 个' +
            (state.scanStat.notMember ? '，跳过非本人会话 ' + state.scanStat.notMember + ' 个' : '') +
            (state.scanStat.failed ? '，取失败 ' + state.scanStat.failed + ' 个' : ''));
          render();
        }
      }
      function attempt(my, tries) {
        return call('/conv/detail/fetch', { conv_id: String(my) })
          .then(function (r) {
            // 失败就重试，重试完还失败才记一笔，不再静默吞掉
            if (r.errno !== 0 || !r.data) {
              // 登录态失效：重试也没用，直接中止并提示重新登录
              if (r.errno === 41114 || r.errno === 41211) {
                state.authFail = true;
                state.abort = true;
                state.abortByUser = false;
                return;
              }
              // 不是本账号的会话：正常现象，跳过，不算失败也不重试
              if (r.errno === ERRNO_NOT_MEMBER) {
                state.scanStat.notMember++;
                return;
              }
              if (tries < MAX_RETRY) {
                return new Promise(function (res) { setTimeout(res, 300 * (tries + 1)); })
                  .then(function () { return attempt(my, tries + 1); });
              }
              state.scanStat.failed++;
              var key = String(r.errno || 'empty');
              state.scanStat.errnos[key] = (state.scanStat.errnos[key] || 0) + 1;
              return;
            }
            var cat = {};
            try { cat = JSON.parse(r.data.categories || '{}'); } catch (e) { cat = {}; }
            var label = cat.default_label || '';
            if (String(label).indexOf('未录客') < 0) return;
            var peer = r.data.peer || {};
            var fl = flagsOf(my);
            state.convs.push({
              convId: String(my),
              custUcid: String(peer.ucid || ''),
              name: peer.remark || r.data.conv_title || peer.name || '',
              last: r.data.mtime || 0,
              first: pickFirstTime(r.data),
              unread: r.data.unread_msg_count || 0,
              sticky: fl.sticky,
              mute: fl.mute
            });
          })
          .catch(function (e) {
            // 登录态失效：重试也没用，直接中止
            if (e && e.authFail) {
              state.authFail = true;
              state.abort = true;
              return;
            }
            if (tries < MAX_RETRY) {
              return new Promise(function (res) { setTimeout(res, 300 * (tries + 1)); })
                .then(function () { return attempt(my, tries + 1); });
            }
            state.scanStat.failed++;
            state.scanStat.errnos['网络'] = (state.scanStat.errnos['网络'] || 0) + 1;
          });
      }
      // 标准并发池：inFlight 明确记录在飞数量。
      // 不能用 idx-done 判断——重试期间 done 不增长，那个差值会虚高，
      // 导致提前认为「没活了」而结束，结果是漏扫（之前版本就栽在这）。
      var inFlight = 0, settled = false;
      function pump() {
        if (settled) return;
        if (state.abort) { settled = true; return resolve(); }
        // 派任务：在飞数未满且还有未派发的
        while (inFlight < CONC && idx < ids.length) {
          (function (my) {
            inFlight++;
            attempt(my, 0).then(function () {
              inFlight--;
              finishOne();
              pump();
            });
          })(ids[idx++]);
        }
        // 全部派完且在飞的都回来了，才算结束
        if (idx >= ids.length && inFlight === 0) { settled = true; return resolve(); }
      }
      pump();
    });
  }

  // ---------------------------------------------------------------- 房源解析
  // 跨域限制说明：im.ke.com 的页面既不能 iframe 嵌入 house.link 的房源页，
  // 也不能直接跨域请求它（实测：iframe 停在 about:blank、XHR 被 CORS 拦），
  // 两个域的 localStorage 也不共享。
  // 但油猴脚本可以匹配房源页域：在房源页标签里同源读 DOM，再用 window.opener
  // 把结果直接回传给打开它的微聊页。剪贴板方案作为手动兜底保留。
  var HOUSE_URL = 'https://house.link.lianjia.com/housedel/view?housedelCode=';
  var HOUSE_STORE = 'im_rechat_house_v1';

  function openHouseTab(code) {
    // 记录本次请求的房源编号，房源页回传时据此校验，避免对错号
    state.pendingCode = code;
    window.open(HOUSE_URL + encodeURIComponent(code), '_blank');
  }

  // 房源页解析完，用 postMessage 把结果送回微聊页
  function postHouseToOpener(h) {
    if (!h) return false;
    try {
      if (window.opener && !window.opener.closed) {
        window.opener.postMessage({ __imRechatHouse: h }, 'https://im.ke.com');
        return true;
      }
    } catch (e) { /* ignore */ }
    return false;
  }

  // 在房源页内（同源）解析房源要素
  function scrapeHousePage() {
    var t = function (sel) { var e = document.querySelector(sel); return e ? (e.innerText || '').trim() : ''; };
    var title = t('.dianping-content') || t('h1');
    var pv = t('.price-view');
    if (!pv) return null;
    var pick = function (re) { var m = pv.match(re); return m ? m[1].trim() : ''; };
    var imgEl = document.querySelector('img[src*=inspection]');
    var img = imgEl ? (imgEl.src || '').replace(/\.600x\.jpg$/, '').replace(/\.280x\.jpg$/, '') : '';
    // 房源编号有两种 URL 形态：housedelCode=123456 和 /ershoufang/123456.html
    var code = (location.href.match(/housedelCode=(\d+)/) || [])[1] ||
      (location.href.match(/\/ershoufang\/(\d+)/) || [])[1] ||
      (location.href.match(/\/(\d{9,})\.html/) || [])[1] || '';
    // 房源所在城市：房源页常在 <城市>.ke.com 或 house.link.lianjia.com/<城市>/ 下
    var city = '';
    var cm = location.hostname.match(/^([a-z]{2,4})\.ke\.com$/i);
    if (cm) city = cm[1].toLowerCase();
    if (!city) {
      var pm = location.pathname.match(/^\/([a-z]{2,4})\//i) || location.href.match(/\/([a-z]{2,4})\/ershoufang/i);
      if (pm && CITY_CODES.indexOf(pm[1].toLowerCase()) >= 0) city = pm[1].toLowerCase();
    }
    if (!city) city = 'sh';
    var priceTxt = (t('.price-view .price') || pv.split('\n')[0] || '').replace(/[^\d.]/g, '');
    var rooms = pick(/户型\s*([\d\-]+)/);
    var m = pv.match(/小区信息\s*[:：]?\s*([^\n(（]{2,30})/);
    return {
      code: code,
      title: title,
      rooms: rooms,
      area: pick(/面积\s*([\d.]+)\s*平/),
      orientation: pick(/朝向\s*([^\s\n,，]{1,4})/),
      floor: pick(/楼层\s*([^\s\n]{1,8})/),
      priceWan: priceTxt,
      img: img,
      resblock: m ? m[1].trim() : '',
      district: (pv.match(/小区信息[^\n(（]*[(（]([^)）]+)[)）]/) || [])[1] || '',
      tags: ['满五', '唯一', '学区', '近地铁', '电梯'].filter(function (k) { return pv.indexOf(k) >= 0 || title.indexOf(k) >= 0; }),
      url: location.href,
      city: city,
      ts: Date.now()
    };
  }

  function parseHouseText(text, code) {
    var t = String(text || '').replace(/\r/g, '');
    var pick = function (re) { var m = t.match(re); return m ? m[1].trim() : ''; };
    return {
      code: String(code),
      rooms: pick(/户型\s*[:：]?\s*([\d\-]{3,9})/),
      area: pick(/面积\s*[:：]?\s*([\d.]+)\s*平/),
      orientation: pick(/朝向\s*[:：]?\s*([^\s\n,，]{1,4})/),
      floor: pick(/楼层\s*[:：]?\s*([^\s\n]{1,8})/),
      priceWan: pick(/(\d+(?:\.\d+)?)\s*(?:万|\n业主预期价)/),
      resblock: pick(/小区信息\s*[:：]?\s*([^\n(（]{2,30})/),
      district: pick(/小区信息[^\n(（]*[(（]([^)）]+)[)）]/),
      // 标题取第一行像标题、且不含数字/字段名的长句；抓不准就留空，卡片标题让经纪人自己填
      title: (function () {
        var cand = t.split('\n').map(function (l) { return l.trim(); }).filter(function (l) {
          return l.length >= 6 && l.length <= 50 && !/\d/.test(l) && l.indexOf('：') < 0 &&
            !/房源编号|分享|业主预期|挂牌|单价|户型|面积|朝向|楼层|状态/.test(l);
        });
        return cand.length ? cand[0] : '';
      })(),
      tags: ['满五', '唯一', '学区', '近地铁', '电梯'].filter(function (k) { return t.indexOf(k) >= 0; })
    };
  }

  function floorWord(f) {
    if (!f) return '';
    if (f.charAt(0) === '低' || f.charAt(0) === '中' || f.charAt(0) === '高') return f.charAt(0);
    return f.split('/')[0];
  }

  // 只用房源页上真实出现的事实；学区、税费这类不给结论，只提示「可核实」
  function composeCopy(h) {
    if (!h) return '';
    h.tags = h.tags || [];
    var lines = [];
    var head = [h.resblock, h.district].filter(Boolean).join('｜');
    if (head) lines.push('【' + head + '】');
    var spec = [];
    if (h.rooms) spec.push(h.rooms.split('-').slice(0, 2).join('室') + '厅');
    if (h.area) spec.push(h.area + '㎡');
    if (h.orientation) spec.push('朝' + h.orientation);
    if (h.floor) spec.push(floorWord(h.floor) + '楼层');
    if (h.priceWan) spec.push('总价 ' + h.priceWan + ' 万');
    if (spec.length) lines.push(spec.join(' · '));

    var pts = [];
    if (h.orientation && h.orientation.indexOf('南') >= 0) pts.push('朝南采光');
    if (h.tags.indexOf('满五') >= 0) pts.push('满五年');
    if (h.tags.indexOf('电梯') >= 0) pts.push('有电梯');
    if (h.tags.indexOf('近地铁') >= 0) pts.push('出行近地铁');
    if (h.floor) pts.push('位于' + floorWord(h.floor) + '楼层');
    if (h.resblock) pts.push('小区' + h.resblock);
    if (pts.length) lines.push('亮点：' + pts.slice(0, 4).join('、'));

    lines.push('房源编号 ' + h.code + '，想看具体格局和看房时间，随时跟我说。');
    return lines.join('\n');
  }

// ---------------------------------------------------------------- 渲染
  function setStatus(text, isErr) {
    if (!ui) return;
    ui.status.textContent = text || '';
    ui.status.className = 'ir-status' + (isErr ? ' ir-err' : '');
  }

  function render() {
    if (!ui) return;
    // 重绘前先把已填的表单内容存下来，重绘后原样还原，避免手填内容被冲掉
    var keep = {};
    if (state.keepFields) {
      ui.body.querySelectorAll('[data-f]').forEach(function (el) {
        keep[el.getAttribute('data-f')] = el.type === 'checkbox' ? el.checked : el.value;
      });
    }
    // 重绘前记住客户列表的滚动位置，重绘后还原，
    // 否则勾一个客户列表就跳回顶部
    var oldList = ui.body.querySelector('.ir-list');
    var listTop = oldList ? oldList.scrollTop : 0;
    var rows = visibleRows();
    var nSel = selCount();
    var kw = (state.filterKw || '').trim();
    var filtering = kw || state.firstFrom || state.firstTo || state.lastFrom || state.lastTo ||
      state.tagSticky !== 'any' || state.tagMute !== 'any' || state.tagSent !== 'any';
    var html = '';

    html += '<div class="ir-tools">';
    html += '<button class="ir-btn ir-primary" data-act="scan"' + (state.scanning ? ' disabled' : '') + '>刷新未录客清单</button>';
    if (state.scanning) html += '<button class="ir-btn" data-act="stop">停止</button>';
    html += '<input class="ir-input ir-filter" data-filter="kw" placeholder="按备注或 UCID 筛选" value="' + esc(state.filterKw || '') + '">';
    html += '<span class="ir-hint"></span>';
    html += '</div>';

    // 时间筛选 + 排序
    html += '<div class="ir-tools ir-tools2">';
    html += '<span class="ir-fl">进线时间</span>' +
      '<input type="date" class="ir-input ir-date" data-filter="firstFrom" value="' + esc(state.firstFrom) + '">' +
      '<span class="ir-dash">~</span>' +
      '<input type="date" class="ir-input ir-date" data-filter="firstTo" value="' + esc(state.firstTo) + '">';
    html += '<span class="ir-fl">最后联系</span>' +
      '<input type="date" class="ir-input ir-date" data-filter="lastFrom" value="' + esc(state.lastFrom) + '">' +
      '<span class="ir-dash">~</span>' +
      '<input type="date" class="ir-input ir-date" data-filter="lastTo" value="' + esc(state.lastTo) + '">';
    html += '<button class="ir-btn" data-act="clear-filters"' + (filtering ? '' : ' disabled') + '>清空筛选</button>';
    html += '</div>';

    // 标签筛选：置顶 / 免打扰 / 已发，各三选一
    html += '<div class="ir-tools ir-tools2 ir-tagbar">';
    html += '<span class="ir-fl">标签</span>' +
      '<span class="ir-fl">置顶</span>' +
      '<select class="ir-input ir-sort" data-filter="tagSticky">' +
        '<option value="any"' + (state.tagSticky === 'any' ? ' selected' : '') + '>不限</option>' +
        '<option value="yes"' + (state.tagSticky === 'yes' ? ' selected' : '') + '>有</option>' +
        '<option value="no"' + (state.tagSticky === 'no' ? ' selected' : '') + '>没有</option>' +
      '</select>' +
      '<span class="ir-fl">免打扰</span>' +
      '<select class="ir-input ir-sort" data-filter="tagMute">' +
        '<option value="any"' + (state.tagMute === 'any' ? ' selected' : '') + '>不限</option>' +
        '<option value="yes"' + (state.tagMute === 'yes' ? ' selected' : '') + '>有</option>' +
        '<option value="no"' + (state.tagMute === 'no' ? ' selected' : '') + '>没有</option>' +
      '</select>' +
      '<span class="ir-fl">近7天</span>' +
      '<select class="ir-input ir-sort" data-filter="tagSent">' +
        '<option value="any"' + (state.tagSent === 'any' ? ' selected' : '') + '>不限</option>' +
        '<option value="yes"' + (state.tagSent === 'yes' ? ' selected' : '') + '>有</option>' +
        '<option value="no"' + (state.tagSent === 'no' ? ' selected' : '') + '>没有</option>' +
      '</select>';
    html += '</div>';

    // 快捷时间档
    var q = [['近7天', -6], ['近30天', -29], ['近90天', -89]];
    html += '<div class="ir-tools ir-tools3">';
    html += '<span class="ir-fl">最后联系快捷</span>';
    q.forEach(function (x) {
      html += '<button class="ir-btn ir-mini" data-quick="last" data-days="' + x[1] + '">' + x[0] + '</button>';
    });
    html += '<span class="ir-fl ir-ml">排序</span>' +
      '<select class="ir-input ir-sort" data-filter="sortBy">' +
        '<option value="last"' + (state.sortBy === 'last' ? ' selected' : '') + '>按最后联系</option>' +
        '<option value="first"' + (state.sortBy === 'first' ? ' selected' : '') + '>按进线时间</option>' +
      '</select>';
    // 城市：卡片跳转链接要用 <城市>.ke.com，脚本自动识别，识别错了可以手改
    html += '<span class="ir-fl ir-ml">城市</span>' +
      '<select class="ir-input ir-sort" data-filter="city">' +
        '<option value="">自动识别</option>' +
        CITY_CODES.map(function (c) {
          return '<option value="' + c + '"' + (prefs().city === c ? ' selected' : '') + '>' + c + '</option>';
        }).join('') +
      '</select>';
    html += '</div>';

    // 批量操作条
    html += '<div class="ir-tools ir-tools3">';
    html += '<button class="ir-btn" data-act="sel-all"' + (rows.length ? '' : ' disabled') + '>全选当前 ' + rows.length + ' 位</button>';
    html += '<button class="ir-btn" data-act="sel-none">清空选中</button>';
    html += '<button class="ir-btn" data-act="sel-invert"' + (rows.length ? '' : ' disabled') + '>反选当前</button>';
    html += '<label class="ir-switch ir-ml">批量上限 <input type="number" class="ir-input ir-num" data-filter="batchMax" min="1" max="2000" value="' +
      state.batchMax + '"></label>';
    html += '</div>';

    if (!rows.length) {
      html += '<div class="ir-empty">' + (state.scanning ? '正在扫描…' :
        (state.convs.length ? '当前筛选下没有客户，换个条件试试' : '还没有数据，点「刷新未录客清单」')) + '</div>';
    } else {
      html += '<div class="ir-list"><table class="ir-table"><thead><tr>' +
        '<th style="width:34px"></th><th>客户</th><th style="width:60px">沉默</th>' +
        '<th style="width:104px">进线时间</th><th style="width:104px">最后联系</th>' +
        '</tr></thead><tbody>';
      rows.forEach(function (c) {
        var days = c.last ? Math.floor((Date.now() - c.last) / 864e5) : 0;
        var sent = !!state.sentIds[c.convId];
        // 三个筛选标签：
        //   置顶 / 免打扰 —— 会话在 config/list 的两张清单里才打得上，
        //                    这两个状态是经纪人在微聊里自己设的
        //   近7天        —— 最后联系在 7 天内，说明最近还有往来，是活跃客户
        var flags = '';
        if (c.sticky) flags += '<span class="ir-tag ir-tag-sticky">置顶</span>';
        if (c.mute) flags += '<span class="ir-tag ir-tag-mute">免打扰</span>';
        if (isRecent(c)) flags += '<span class="ir-tag ir-tag-recent">近7天</span>';
        html += '<tr data-conv="' + esc(c.convId) + '"' + (sent ? ' class="ir-sent"' : '') + '>' +
          '<td><input type="checkbox" data-pick="' + esc(c.convId) + '"' + (state.selected[c.convId] ? ' checked' : '') + '></td>' +
          '<td><div class="ir-name">' + esc(c.name || '（无备注）') + flags +
            (sent ? '<span class="ir-tag ir-tag-sent">已推房源</span>' : '') + '</div>' +
            '<div class="ir-sub">' + esc(c.custUcid) + '</div></td>' +
          '<td>' + (days > 0 ? days + ' 天' : '今天') + '</td>' +
          '<td class="ir-sub">' + (c.first ? esc(fmt(c.first)) : '—') + '</td>' +
          '<td class="ir-sub">' + esc(fmt(c.last)) + '</td></tr>';
      });
      html += '</tbody></table></div>';
    }
    html += sendBlockHTML(nSel);
    ui.body.innerHTML = html;
    if (state.keepFields) {
      ui.body.querySelectorAll('[data-f]').forEach(function (el) {
        var k = el.getAttribute('data-f');
        if (keep[k] === undefined) return;
        if (el.type === 'checkbox') { el.checked = keep[k]; return; }
        // 房源解析出的字段以 state.house 为准，不用旧的手填值覆盖；
        // 文案只在「解析刚完成、人还没改过」时用自动文案覆盖，人工改过就保留
        if (k === 'text' && state.copyEdited) return;
        if (state.house && ['rooms', 'area', 'ori', 'price', 'text', 'title', 'img', 'houseCode'].indexOf(k) >= 0) return;
        el.value = keep[k];
      });
    }
    // 还原列表滚动位置与筛选框的焦点/光标
    var newList = ui.body.querySelector('.ir-list');
    if (newList && listTop) newList.scrollTop = listTop;
    // 筛选框的焦点与光标由它自己的 oninput 处理（见 bindBody），这里不再重复处理
    bindBody();
    // 工具条上的「已选 N / 上限 / 命中数」是空的 span，重绘后必须补一次
    updateSelCount();
  }

  function sendBlockHTML(nSel) {
    var h = state.house;
    var v = function (k, d) { return h && h[k] != null && h[k] !== '' ? h[k] : (d || ''); };
    var val = function (k) { return h && h[k] ? ' value="' + esc(h[k]) + '"' : ''; };
    return '<div class="ir-send">' +
      '<div class="ir-row"><label>房源编号</label><input class="ir-input" data-f="houseCode" placeholder="如 107115443337"' +
        (h && h.code ? ' value="' + esc(h.code) + '"' : '') + '>' +
        '<button class="ir-btn ir-primary" data-act="open-house">读取房源</button>' +
        '<button class="ir-btn" data-act="paste">手动粘贴</button></div>' +
      (h ? '<div class="ir-src">字段来源：房源页自动读取' +
        (h.resblock ? ' · ' + esc(h.resblock) : '') +
        (h.tags && h.tags.length ? ' · ' + esc(h.tags.join(' / ')) : '') +
        '。以上都可手动改。</div>' : '') +
      '<div class="ir-row"><label>卡片标题</label><input class="ir-input" data-f="title" placeholder="如 两居 南北通透 精装"' + val('title') + '></div>' +
      '<div class="ir-row"><label>首图</label><input class="ir-input" data-f="img" placeholder="房源首页第一张图的完整地址"' +
        (h && h.img ? ' value="' + esc(h.img) + '"' : '') + '></div>' +
      '<div class="ir-row ir-grid">' +
        '<span><label>居室</label><input class="ir-input" data-f="rooms" placeholder="2"' +
          (h && h.rooms ? ' value="' + esc(h.rooms.split('-')[0]) + '"' : '') + '></span>' +
        '<span><label>面积(㎡)</label><input class="ir-input" data-f="area" placeholder="89"' + val('area') + '></span>' +
      '</div>' +
      '<div class="ir-row ir-grid">' +
        '<span><label>朝向</label><input class="ir-input" data-f="ori" placeholder="南"' + val('orientation') + '></span>' +
        '<span><label>总价(万)</label><input class="ir-input" data-f="price" placeholder="420"' + val('priceWan') + '></span>' +
      '</div>' +
      '<div class="ir-row"><label>配文</label><textarea class="ir-input ir-ta" data-f="text" placeholder="点「读取房源」自动生成，可直接改">' +
        esc(state.copy || '') + '</textarea></div>' +
      '<div class="ir-actions">' +
        '<button class="ir-btn" data-act="preview"' + (nSel ? '' : ' disabled') + '>预览</button>' +
        '<button class="ir-btn ir-primary" data-act="send"' + (nSel ? '' : ' disabled') + '>发送</button>' +
        '<label class="ir-switch"><input type="checkbox" data-f="arm"> 允许真实发送</label>' +
      '</div>' +
      '<div class="ir-log"></div>' +
      '</div>';
  }

  function bindBody() {
    var body = ui.body;
    var b = body.querySelector('[data-act="scan"]');
    if (b) b.onclick = function () { scan(); };
    b = body.querySelector('[data-act="stop"]');
    if (b) b.onclick = function () {
      state.abort = true;
      setStatus('正在停止，等在途请求结束…');
    };
    b = body.querySelector('[data-act="preview"]');
    if (b) b.onclick = function () { doPreview(); };
    b = body.querySelector('[data-act="send"]');
    if (b) b.onclick = function () { doSend(); };
    b = body.querySelector('[data-act="open-house"]');
    if (b) b.onclick = function () {
      var code = ui.body.querySelector('[data-f="houseCode"]').value.trim();
      if (!code) { setStatus('先填房源编号', true); return; }
      openHouseTab(code);
      setStatus('已在新标签打开房源页。等页面加载完会自动读取，切回本页字段就带出来了');
    };
    b = body.querySelector('[data-act="paste"]');
    if (b) b.onclick = function () { pasteHouse(); };
    var fk = body.querySelector('[data-filter="kw"]');
    if (fk) {
      fk.oninput = function () {
        state.filterKw = fk.value;
        var pos = fk.selectionStart;
        render();
        var again = ui.body.querySelector('[data-filter="kw"]');
        if (again) { again.focus(); try { again.setSelectionRange(pos, pos); } catch (e) {} }
      };
    }

    // 时间筛选输入框：改完立刻生效，不抢焦点（日期选择器需要自己弹出）
    ['firstFrom', 'firstTo', 'lastFrom', 'lastTo'].forEach(function (k) {
      var el = body.querySelector('[data-filter="' + k + '"]');
      if (!el) return;
      el.onchange = function () {
        state[k] = el.value || '';
        render();
      };
    });

    // 排序
    var srt = body.querySelector('[data-filter="sortBy"]');
    if (srt) srt.onchange = function () { state.sortBy = srt.value; render(); };

    // 标签筛选：置顶 / 免打扰 / 已发
    ['tagSticky', 'tagMute', 'tagSent'].forEach(function (k) {
      var el = body.querySelector('[data-filter="' + k + '"]');
      if (!el) return;
      el.onchange = function () {
        state[k] = el.value || 'any';
        render();
      };
    });

    // 城市（卡片跳转链接用）
    var ct = body.querySelector('[data-filter="city"]');
    if (ct) ct.onchange = function () {
      savePrefs({ city: ct.value || '' });
      setStatus(ct.value ? '卡片跳转链接已固定为 ' + ct.value + '.ke.com' : '城市改为自动识别');
      render();
    };

    // 批量上限：输入完再落盘，避免边输边重绘
    var bm = body.querySelector('[data-filter="batchMax"]');
    if (bm) bm.onchange = function () {
      var n = Math.round(Number(bm.value));
      if (!isFinite(n) || n < 1) n = 1;
      if (n > 2000) n = 2000;
      state.batchMax = n;
      savePrefs({ batchMax: n });
      setStatus('批量上限已改为 ' + n + ' 位');
      render();
    };

    // 快捷时间档
    body.querySelectorAll('[data-quick="last"]').forEach(function (btn) {
      btn.onclick = function () {
        var days = Number(btn.getAttribute('data-days')) || 0;
        state.lastFrom = todayStr(days);
        state.lastTo = todayStr(0);
        render();
      };
    });

    // 清空筛选
    b = body.querySelector('[data-act="clear-filters"]');
    if (b) b.onclick = function () {
      state.filterKw = ''; state.firstFrom = ''; state.firstTo = '';
      state.lastFrom = ''; state.lastTo = '';
      state.tagSticky = 'any'; state.tagMute = 'any'; state.tagSent = 'any';
      render();
    };

    // 批量勾选：只作用于「当前筛选结果」，不碰筛掉的人
    b = body.querySelector('[data-act="sel-all"]');
    if (b) b.onclick = function () {
      var rows = visibleRows();
      var n = selCount();
      var room = state.batchMax - n;
      if (room <= 0) { setStatus('已达批量上限 ' + state.batchMax + ' 位，先调高上限或清空选中', true); return; }
      var add = 0;
      rows.forEach(function (c) {
        if (state.selected[c.convId]) return;
        if (add >= room) return;
        state.selected[c.convId] = true;
        add++;
      });
      setStatus(add < rows.length
        ? '已选 ' + add + ' 位，剩余 ' + (rows.length - add) + ' 位超出批量上限 ' + state.batchMax
        : '已全选 ' + add + ' 位');
      updateSelCount();
      syncChecks();
    };
    b = body.querySelector('[data-act="sel-none"]');
    if (b) b.onclick = function () {
      state.selected = {};
      setStatus('已清空选中');
      updateSelCount();
      syncChecks();
    };
    b = body.querySelector('[data-act="sel-invert"]');
    if (b) b.onclick = function () {
      var rows = visibleRows();
      var over = 0;
      rows.forEach(function (c) {
        if (state.selected[c.convId]) { delete state.selected[c.convId]; return; }
        if (selCount() >= state.batchMax) { over++; return; }
        state.selected[c.convId] = true;
      });
      setStatus(over ? '反选后有 ' + over + ' 位超出批量上限，未选上' : '已反选当前 ' + rows.length + ' 位');
      updateSelCount();
      syncChecks();
    };

    body.querySelectorAll('[data-f="text"]').forEach(function (ta) {
      ta.oninput = function () { state.copyEdited = true; };
    });
    body.querySelectorAll('[data-pick]').forEach(function (cb) {
      cb.onchange = function () {
        if (cb.checked && selCount() >= state.batchMax) {
          cb.checked = false;
          setStatus('已达批量上限 ' + state.batchMax + ' 位，先调高上限或清空选中', true);
          return;
        }
        state.selected[cb.getAttribute('data-pick')] = cb.checked;
        // 勾选不重绘整个列表：只改已选计数，
        // 这样滚动位置、鼠标位置都原样保留，连续勾选不用重新定位
        updateSelCount();
      };
    });
  }

  // 把已发过的行就地标灰 + 打「已发」标，不重建列表（保住滚动位置和日志）
  function markSentRows() {
    if (!ui) return;
    ui.body.querySelectorAll('.ir-list tr[data-conv]').forEach(function (tr) {
      var id = tr.getAttribute('data-conv');
      if (!state.sentIds[id]) return;
      tr.classList.add('ir-sent');
      var nm = tr.querySelector('.ir-name');
      // 只看「已推房源」这一个标签：置顶/免打扰/近7天也用 .ir-tag，不能拿它当判据，
      // 否则有这些标签的客户就永远打不上「已推房源」
      if (nm && !nm.querySelector('.ir-tag-sent')) {
        var tag = document.createElement('span');
        tag.className = 'ir-tag ir-tag-sent';
        tag.textContent = '已推房源';
        nm.appendChild(tag);
      }
    });
  }

  // 批量勾选后把可见的复选框状态同步到 DOM，不重建列表（保住滚动位置）
  function syncChecks() {
    if (!ui) return;
    ui.body.querySelectorAll('[data-pick]').forEach(function (cb) {
      cb.checked = !!state.selected[cb.getAttribute('data-pick')];
    });
  }

  // 只更新工具条上的已选人数，不重建 DOM
  function updateSelCount() {
    var n = selCount();
    var hint = ui.body.querySelector('.ir-hint');
    if (!hint) return;
    var total = state.convs.length;
    var shown = visibleRows().length;
    var hit = '';
    if (shown !== total) hit = ' · 当前筛选 ' + shown + ' / 共 ' + total;
    hint.innerHTML = '已选 <b>' + n + '</b> / 上限 ' + state.batchMax + hit;
    // 预览与发送按钮在没选人时是禁用的，选上人后要放开
    var pv = ui.body.querySelector('[data-act="preview"]');
    if (pv) pv.disabled = !n;
    var sd = ui.body.querySelector('[data-act="send"]');
    if (sd) sd.disabled = !n;
  }

  // ---------------------------------------------------------------- 读取房源
  function pasteHouse() {
    var inp = ui.body.querySelector('[data-f="houseCode"]');
    var code = (inp ? inp.value.trim() : '');
    if (!/^\d{6,}$/.test(code) && state.house && state.house.code) code = state.house.code;
    if (!/^\d{6,}$/.test(code)) { setStatus('先在上面填房源编号（9~12 位数字）', true); return; }
    if (!navigator.clipboard || !navigator.clipboard.readText) {
      setStatus('当前浏览器不允许读取剪贴板，请手动把页面信息填进下面的框里', true);
      return;
    }
    navigator.clipboard.readText().then(function (txt) {
      if (!txt || txt.length < 30) {
        setStatus('剪贴板里内容太少。请在房源页全选（Ctrl+A）复制后再来', true);
        return;
      }
      var h = parseHouseText(txt, code);
      var got = ['rooms', 'area', 'orientation', 'priceWan'].filter(function (k) { return h[k]; });
      if (!got.length) {
        setStatus('没从剪贴板里认出房源字段，确认复制的是房源页正文，或手动填写', true);
        return;
      }
      state.house = h;
      state.copy = composeCopy(h);
      setStatus('已解析（' + got.length + ' 项字段），文案已生成，可直接修改');
      render();
    }).catch(function () {
      setStatus('读取剪贴板被拒绝：请允许剪贴板权限，或手动填写', true);
    });
  }

// ---------------------------------------------------------------- 发送
  function fields() {
    var o = {};
    ui.body.querySelectorAll('[data-f]').forEach(function (el) {
      o[el.getAttribute('data-f')] = el.type === 'checkbox' ? el.checked : el.value.trim();
    });
    return o;
  }

  // 卡片跳转链接要带上城市：<城市拼音>.ke.com。
  // im.ke.com 是全国通用入口，所以从 referer / 来源页里找城市域名。
  // 找不到时按上海兜底（当前主要使用地）。
  function currentCity() {
    // 优先级：用户手动指定 > 房源页回传的城市（房源实际所在地，最准）> 来源页域名 > 上海兜底
    var pref = prefs();
    if (pref.city) return pref.city;
    if (state.house && state.house.city) return state.house.city;
    var tries = [document.referrer || '', location.href || ''];
    for (var i = 0; i < tries.length; i++) {
      var m = String(tries[i]).match(/https?:\/\/([a-z]{2,4})\.ke\.com/i);
      if (m && CITY_CODES.indexOf(m[1].toLowerCase()) >= 0) return m[1].toLowerCase();
    }
    return 'sh';
  }

  function buildCard(f) {
    // 接口按 PayloadCardOfSecondHouse 严格校验：除 houseCode/houseName/orientation/schemeUrl 外，
    // area、price、houseBedroomCount、houseHallCount、houseType、houseState、isPriceNotOnly 都必须是数字，
    // 传字符串会报 41103（cannot unmarshal string into ... float64）。改成数值再发。
    var num = function (v, d) { var n = Number(v); return isFinite(n) ? n : (d || 0); };
    var rooms = String(f.rooms || '').split(/[-室厅卫]/).filter(Boolean)[0] || '';
    var bedroom = Math.round(num(rooms, 0));
    var priceYuan = Math.round(num(f.price, 0) * 10000);
    var area = Math.round(num(f.area, 0) * 100) / 100;
    var title = (f.title || '').trim() ||
      ((bedroom ? bedroom + '室' : '') + (area ? area + '㎡' : '') + (f.ori ? ' ' + f.ori : '')).trim() || '房源推荐';
    return {
      houseCode: f.houseCode,
      houseType: 1,          // 1 = 二手房
      houseState: 1,         // 1 = 在售
      houseName: title,
      houseImgUrl: (f.img || '').trim(),
      houseHallCount: Math.max(0, bedroom ? bedroom - 1 : 0),
      houseBedroomCount: bedroom,
      area: area,
      price: priceYuan,
      orientation: f.ori || '',
      schemeUrl: 'https://' + currentCity() + '.ke.com/ershoufang/' + f.houseCode + '.html',
      isPriceNotOnly: 0
    };
  }

  // 卡片下发前自检：缺首图或关键数值为 0 就拦下，避免发出空白卡
  function cardProblems(card) {
    var p = [];
    if (!card.houseCode) p.push('缺房源编号');
    if (!card.houseImgUrl) p.push('缺首图地址（不填卡片会是空白图）');
    if (!card.houseBedroomCount) p.push('居室必须是数字，如 2');
    if (!card.area) p.push('面积必须是数字，如 98');
    if (!card.price) p.push('总价必须是数字（万），如 968');
    return p;
  }

  // 按客户 UCID 建/取会话。幂等：已存在返回同一个 conv_id。
  // 这是拿到「与某客户的会话」的唯一入口——会话列表接口在多数账号下返空。
  function createConv(custUcid) {
    return call('/conv/create', { members: custUcid, conv_type: '1' }, 'POST').then(function (r) {
      if (r.errno !== 0) return { err: r.errno + ' ' + (r.error || '会话创建失败') };
      var d = r.data || {};
      if (!d.conv_id) return { err: '会话创建失败：没拿到 conv_id' };
      return { convId: String(d.conv_id) };
    });
  }

  function logEl() {
    // body 每次渲染都会重建，缓存引用会失效，必须现取
    return ui && ui.body.querySelector('.ir-log');
  }

  function log(line, cls) {
    if (!logEl()) return;
    var d = document.createElement('div');
    d.className = 'ir-line ' + (cls || '');
    d.textContent = line;
    var box = logEl();
    box.appendChild(d);
    box.scrollTop = box.scrollHeight;
  }

  // 汇总本次要发的数据（按技能口径：房源编号 + 文案 + 客户 UCID 列表）
  function collect(dry) {
    var sel = state.convs.filter(function (c) { return state.selected[c.convId]; });
    var f = fields();
    var err = [];
    if (!sel.length) err.push('还没选客户');
    if (!f.houseCode) err.push('缺房源编号');
    if (!f.text) err.push('缺配文');
    if (err.length) { setStatus(err.join('；'), true); return null; }

    var card = buildCard(f);
    var bad = cardProblems(card);
    if (bad.length) {
      setStatus('卡片还发不出去：' + bad.join('；'), true);
      return null;
    }
    var blocked = sel.filter(function (c) { return recentSame(c.custUcid, f.houseCode); });
    if (blocked.length) {
      setStatus(blocked.length + ' 位客户在 ' + CFG.REPEAT_DAYS + ' 天内已推过这套房，已跳过：' +
        blocked.map(function (c) { return c.name || c.custUcid; }).join('、'), true);
    }
    var targets = sel.filter(function (c) { return blocked.indexOf(c) < 0; });
    if (!targets.length) return null;
    return { card: card, text: f.text, houseCode: f.houseCode, arm: f.arm, targets: targets };
  }

  // 预览：只把将要发出的内容打出来，不发任何消息
  function doPreview() {
    var d = collect(true);
    if (!d) return;
    logEl().innerHTML = '';
    log('【预览】将发送给 ' + d.targets.length + ' 位客户');
    d.targets.forEach(function (c) { log('· ' + (c.name || c.custUcid) + '（' + c.custUcid + '）'); });
    log('房源编号：' + d.houseCode);
    log('卡片：' + d.card.houseName + '｜' + d.card.houseBedroomCount + '室' + d.card.area + '㎡ 朝向' + d.card.orientation +
      '｜' + (d.card.price / 10000) + ' 万（价格字段 ' + d.card.price + ' 元）');
    log('首图：' + d.card.houseImgUrl + '｜跳转：' + d.card.schemeUrl);
    log('配文：' + d.text);
    log('每个客户将收到 1 条房源卡片 + 1 条文案。确认无误后点「发送」。');
  }

  // 发送：按技能口径逐个客户走「建会话 → 发卡片 → 发文案」
  function doSend() {
    if (state.sending) return;
    var d = collect(false);
    if (!d) return;
    if (!d.arm) { setStatus('发送开关没打开，先在下方勾选「允许真实发送」', true); return; }

    if (!window.confirm('将向 ' + d.targets.length + ' 位客户发送房源 ' + d.houseCode +
      '（每人 1 条卡片 + 1 条文案）。消息发出后不可撤回，确定？')) return;

    state.sending = true;
    if (logEl()) logEl().innerHTML = '';
    var okCount = 0, failCount = 0;
    loadCrypto().then(function () {
      var chain = Promise.resolve();
      d.targets.forEach(function (c, i) {
        chain = chain.then(function () {
          log('[' + (i + 1) + '/' + d.targets.length + '] ' + (c.name || c.custUcid) + ' 发送中…');
          return sendOne(c, d.card, d.text).then(function (msg) {
            var ok = msg.indexOf('成功') === 0;
            if (ok) okCount++; else failCount++;
            log('    ' + msg, ok ? 'ir-ok' : 'ir-line-bad');
            // 发完这位就把他从选中里摘掉，并标灰：不用再一个个手动取消勾选
            delete state.selected[c.convId];
            state.sentIds[c.convId] = true;
            // 与个人技能一致：相邻客户间隔 0.5 秒，避免瞬时连发被限流
            return new Promise(function (r) { setTimeout(r, 500); });
          });
        });
      });
      return chain;
    }).catch(function (e) {
      log('中断：' + e.message, 'ir-line-bad');
    }).then(function () {
      state.sending = false;
      // 发完不整块重绘——重绘会把下面刚写好的发送日志冲掉。
      // 只就地更新：复选框取消、行标「已发」、计数。
      syncChecks();
      markSentRows();
      updateSelCount();
      setStatus('本批处理完毕：成功 ' + okCount + ' 位' + (failCount ? '，失败 ' + failCount + ' 位（原因见下方日志）' : '') +
        '；已发的客户已自动取消勾选并标灰');
    });
  }

  // 按个人技能（ke-ucid-house-batch-share，技能号 97615）的口径发送：
  //   1) POST /conv/create  members=<客户 UCID>, conv_type=1  幂等拿到 conv_id
  //   2) POST /msg/send     msg_type=1，payload 是房源卡片 JSON，带 msg_attr 里的 house_code
  //   3) POST /msg/send     msg_type=-1，payload 是文案原文
  // 三步缺一不可：少发文案客户就只收到一张卡片。
  function sendOne(c, card, text) {
    var stamp = String(Date.now());
    var localId = stamp + String(Math.floor(Math.random() * 900) + 100);

    // 第一步：按 UCID 拿会话。已有 convId 时也走一遍，保证与技能口径一致。
    return createConv(c.custUcid).then(function (cv) {
      var convId = cv.convId || c.convId;
      if (!convId) {
        ledgerAdd({ ts: Date.now(), ok: false, custUcid: c.custUcid, convId: c.convId, houseCode: card.houseCode, err: cv.err });
        return '失败：' + (cv.err || '会话创建失败');
      }
      // 第二步：房源卡片。msg_attr 里带 house_code，卡片才能关联到房源。
      var cardParams = {
        conv_id: convId,
        msg_local_id: localId,
        msg_type: '1',
        msg_payload: JSON.stringify(card),
        msg_attr: JSON.stringify({ biz_src: { port: '', app_data: {}, house_code: card.houseCode } })
      };
      return call('/msg/send', cardParams, 'POST').then(function (r) {
        if (r.errno !== 0) {
          ledgerAdd({ ts: Date.now(), ok: false, custUcid: c.custUcid, convId: convId, houseCode: card.houseCode, err: r.errno + ' ' + (r.error || '') });
          return '失败：' + r.errno + ' ' + (r.error || '');
        }
        if (!text) {
          ledgerAdd({ ts: Date.now(), ok: true, custUcid: c.custUcid, convId: convId, houseCode: card.houseCode, err: '' });
          return '成功：卡片已发出';
        }
        // 第三步：文案原文
        var textParams = {
          conv_id: convId,
          msg_local_id: String(Number(localId) + 1),
          msg_type: '-1',
          msg_payload: text
        };
        return call('/msg/send', textParams, 'POST').then(function (r2) {
          var ok = r2.errno === 0;
          ledgerAdd({ ts: Date.now(), ok: ok, custUcid: c.custUcid, convId: convId, houseCode: card.houseCode, err: ok ? '' : r2.errno + ' ' + (r2.error || '') });
          return ok ? '成功：卡片＋文案已发出' : '卡片已发，文案失败：' + r2.errno + ' ' + (r2.error || '');
        });
      });
    }).catch(function (e) {
      ledgerAdd({ ts: Date.now(), ok: false, custUcid: c.custUcid, convId: c.convId, houseCode: card.houseCode, err: String(e.message) });
      return '失败：' + e.message;
    });
  }

  // ---------------------------------------------------------------- 样式与壳
  function shellHTML() {
    // 标题栏右侧显示当前登录经纪人的 UCID：
    // 一眼就能确认「面板看到的是我自己名下的客户」，排除串号疑虑。
    var who = myUcid();
    return '<button class="ir-launcher">复聊</button>' +
      '<div class="ir-panel">' +
        '<div class="ir-head"><span>未录客复聊</span>' +
          '<span class="ir-who">' + (who ? '当前身份 ' + esc(who) : '未读取到登录身份') + '</span>' +
          '<button class="ir-close">×</button></div>' +
        '<div class="ir-status">准备就绪</div>' +
        '<div class="ir-src"></div>' +
        '<div class="ir-cats"></div>' +
        '<div class="ir-body"></div>' +
      '</div>';
  }

  function bindStyle() {
    var css = '' +
      '#im-rechat-root{font:13px/1.6 -apple-system,"PingFang SC","Microsoft YaHei",sans-serif;color:#16202b}' +
      '#im-rechat-root .ir-launcher{position:fixed;right:18px;bottom:90px;z-index:2147483000;background:#1a66ff;color:#fff;border:0;border-radius:20px;padding:9px 16px;font-size:13px;box-shadow:0 4px 14px rgba(26,102,255,.35);cursor:pointer}' +
      '#im-rechat-root .ir-launcher.ir-hidden{display:none}' +
      // 面板尺寸跟着窗口走：宽取 62vw，夹在 520~1100px；高取 86vh，夹在 480px 以内不超窗口。
      // 小屏（<820px）自动收成整宽贴边，避免把聊天区挤没。
      '#im-rechat-root .ir-panel{position:fixed;right:16px;bottom:16px;z-index:2147483001;' +
        'width:clamp(520px,62vw,1100px);height:clamp(480px,86vh,calc(100vh - 32px));' +
        'background:#fff;border:1px solid #dfe6ef;border-radius:12px;box-shadow:0 12px 40px rgba(16,32,48,.18);' +
        'display:none;flex-direction:column;overflow:hidden}' +
      '#im-rechat-root .ir-panel.ir-open{display:flex}' +
      '@media (max-width:820px){#im-rechat-root .ir-panel{left:8px;right:8px;bottom:8px;width:auto;height:calc(100vh - 16px);max-height:none}}' +
      '#im-rechat-root .ir-head{display:flex;justify-content:space-between;align-items:center;padding:11px 14px;background:#16202b;color:#fff;font-weight:600}' +
      '#im-rechat-root .ir-who{margin-left:auto;margin-right:10px;font-size:11px;font-weight:400;color:#9fb3c8}' +
      '#im-rechat-root .ir-close{background:none;border:0;color:#fff;font-size:18px;cursor:pointer}' +
      '#im-rechat-root .ir-status{padding:7px 14px;background:#f6f8fb;color:#5b6b7c;font-size:12px;border-bottom:1px solid #eef1f6}' +
      '#im-rechat-root .ir-status.ir-err{background:#fff2ef;color:#b42318}' +
      '#im-rechat-root .ir-src{font-size:11px;color:#8a99a8;padding:0 14px;background:#f6f8fb;border-bottom:1px solid #eef1f6}' +
      '#im-rechat-root .ir-src:empty{display:none}' +
      '#im-rechat-root .ir-cats{font-size:11px;color:#5b6b7c;padding:0 14px 3px;background:#f6f8fb;border-bottom:1px solid #eef1f6;line-height:1.5}' +
      '#im-rechat-root .ir-cats:empty{display:none}' +
      '#im-rechat-root .ir-body{overflow:auto;padding:10px 12px 14px;flex:1 1 auto;min-height:0}' +
      '#im-rechat-root .ir-tools{display:flex;gap:8px;align-items:center;margin-bottom:8px;flex-wrap:wrap}' +
      '#im-rechat-root .ir-btn{background:#fff;border:1px solid #cfd8e3;border-radius:6px;padding:5px 10px;font-size:12.5px;cursor:pointer}' +
      '#im-rechat-root .ir-btn:hover{border-color:#1a66ff;color:#1a66ff}' +
      '#im-rechat-root .ir-btn:disabled{opacity:.5;cursor:not-allowed}' +
      '#im-rechat-root .ir-primary{background:#1a66ff;border-color:#1a66ff;color:#fff}' +
      '#im-rechat-root .ir-primary:hover{color:#fff;opacity:.92}' +
      '#im-rechat-root .ir-hint{font-size:12px;color:#5b6b7c;margin-left:auto}' +
      '#im-rechat-root .ir-empty{padding:26px 0;text-align:center;color:#8a97a6;font-size:12.5px}' +
      // 列表高度取面板剩余空间的四成左右，窗口越大看到的行越多
      '#im-rechat-root .ir-list{height:clamp(180px,32vh,560px);overflow-y:auto;border:1px solid #eef1f6;border-radius:7px;margin-bottom:4px}' +
      '#im-rechat-root .ir-list .ir-table{width:100%;border-collapse:collapse;font-size:12.5px}' +
      '#im-rechat-root .ir-list .ir-table thead th{position:sticky;top:0;z-index:1}' +
      '#im-rechat-root .ir-filter{width:200px;flex:none}' +
      '#im-rechat-root .ir-tools2,#im-rechat-root .ir-tools3{gap:6px}' +
      '#im-rechat-root .ir-tools2 .ir-input{flex:none}' +
      '#im-rechat-root .ir-fl{color:#5b6b7c;font-size:12px;white-space:nowrap}' +
      '#im-rechat-root .ir-ml{margin-left:auto}' +
      '#im-rechat-root .ir-dash{color:#a8b4c2;font-size:12px}' +
      '#im-rechat-root .ir-date{width:132px;padding:3px 6px;font-size:12px}' +
      '#im-rechat-root .ir-mini{padding:3px 8px;font-size:12px}' +
      '#im-rechat-root .ir-sort{padding:3px 6px;font-size:12px;width:118px;flex:none}' +
      '#im-rechat-root .ir-num{width:68px;padding:3px 6px;font-size:12px;flex:none}' +
      '#im-rechat-root .ir-switch.ir-ml{display:flex;gap:5px;align-items:center}' +
      // 已发过的行淡出并打标，一眼看出还剩谁没发
      '#im-rechat-root .ir-table tr.ir-sent td{opacity:.55}' +
      '#im-rechat-root .ir-tag{display:inline-block;margin-left:6px;padding:0 5px;border-radius:3px;' +
        'background:#e8f0ff;color:#1a66ff;font-size:10.5px;font-weight:400;vertical-align:1px}' +
      // 置顶（橙）/ 免打扰（灰蓝）/ 近7天（绿），一眼能和「已推房源」区分开
      '#im-rechat-root .ir-tag-sticky{background:#fff3e0;color:#d9760a}' +
      '#im-rechat-root .ir-tag-mute{background:#eef1f5;color:#6b7a8d}' +
      '#im-rechat-root .ir-tag-recent{background:#e6f7ee;color:#1d9a63}' +
      '#im-rechat-root .ir-tag-sent{background:#e8f0ff;color:#1a66ff}' +
      '#im-rechat-root .ir-table th{text-align:left;color:#5b6b7c;font-weight:500;padding:5px 6px;border-bottom:1px solid #e3e9f0;background:#fafbfd}' +
      '#im-rechat-root .ir-table td{padding:6px;border-bottom:1px solid #f0f3f7;vertical-align:middle}' +
      '#im-rechat-root .ir-name{font-weight:600}' +
      '#im-rechat-root .ir-sub{color:#8a97a6;font-size:11.5px}' +
      '#im-rechat-root .ir-src{margin:2px 0 8px;padding:5px 8px;background:#f2f7ff;color:#3c5680;font-size:11.5px;border-radius:5px;line-height:1.5}' +
      '' +
      '#im-rechat-root .ir-send{margin-top:14px;border-top:1px dashed #dfe6ef;padding-top:12px}' +
      '#im-rechat-root .ir-row{display:flex;gap:8px;align-items:center;margin-bottom:8px}' +
      '#im-rechat-root .ir-row label{width:62px;flex:none;color:#5b6b7c;font-size:12px}' +
      '#im-rechat-root .ir-row.ir-grid{gap:10px}' +
      '#im-rechat-root .ir-row.ir-grid span{flex:1;min-width:0;display:flex;flex-direction:column;gap:3px;align-items:stretch}' +
      '#im-rechat-root .ir-row.ir-grid span label{width:auto;font-size:11.5px}' +
      '#im-rechat-root .ir-input{flex:1;border:1px solid #cfd8e3;border-radius:6px;padding:5px 8px;font-size:12.5px;min-width:0}' +
      '#im-rechat-root .ir-ta{min-height:64px;resize:vertical;font-family:inherit}' +
      '#im-rechat-root .ir-actions{display:flex;gap:10px;align-items:center;margin-top:4px}' +
      '#im-rechat-root .ir-switch{font-size:12px;color:#5b6b7c;display:flex;gap:5px;align-items:center}' +
      '#im-rechat-root .ir-log{margin-top:10px;max-height:170px;overflow:auto;background:#16202b;color:#dbe6f4;border-radius:6px;padding:8px 10px;font-size:12px;white-space:pre-wrap;word-break:break-all}' +
      '#im-rechat-root .ir-log:empty{display:none}' +
      '#im-rechat-root .ir-ok{color:#4ade80}' +
      '#im-rechat-root .ir-line-bad{color:#fca5a5}';
    var s = document.createElement('style');
    s.textContent = css;
    document.head.appendChild(s);
  }

  // ---------------------------------------------------------------- 启动
  // 房源页回传的通道。监听器始终调用 window.__imRechat 上「当前」的 API，
  // 这样重复注入时旧闭包不会用旧 state 抢走数据。
  window.addEventListener('message', function (e) {
    if (!e.data || !e.data.__imRechatHouse) return;
    // 只接受房源页域回传的数据（house.link.lianjia.com / m.ke.com / sh.ke.com）
    var host = e.origin ? e.origin.replace(/^https?:\/\//, '').replace(/:\d+$/, '') : '';
    var ok = /(^|\.)house\.link\.lianjia\.com$/.test(host) || /(^|\.)(m|sh)\.ke\.com$/.test(host);
    if (!ok) return;
    var api = window.__imRechat;
    if (api && api.applyHouse) api.applyHouse(e.data.__imRechatHouse);
  });

  function boot() {
    // 房源页分支：脚本在房源页域内运行时，同源读 DOM，把结果回传给微聊页
    if (!/im\.ke\.com$/.test(location.hostname)) {
      // 只在确实是房源页时干活。@match 覆盖了所有城市域名，
      // 否则在客源页、门店页等无关页面上也会跑一遍。
      if (!/\/ershoufang\/|\/housedel\/|housedelCode=/.test(location.pathname + location.search)) return;
      var scraped = scrapeHousePage();
      if (scraped && scraped.code) {
        var sent = postHouseToOpener(scraped);
        var badge = document.createElement('div');
        badge.style.cssText = 'position:fixed;right:18px;bottom:18px;z-index:2147483000;background:#0f766e;color:#fff;' +
          'padding:10px 14px;border-radius:8px;font:13px/1.6 -apple-system,"PingFang SC",sans-serif;box-shadow:0 4px 14px rgba(0,0,0,.2)';
        badge.textContent = sent
          ? '房源 ' + scraped.code + ' 已读取并送回微聊页，可切回去填表'
          : '房源 ' + scraped.code + ' 已读取（未找到来源页，可手动粘贴）';
        document.body.appendChild(badge);
        setTimeout(function () { badge.remove(); }, 6000);
      }
      return;
    }
    if (!document.getElementById('im-rechat-root')) mount();
    refreshIdentity();
    render();
  }

  // 每次页面刷新 / 面板重新打开时，重新读取一次登录身份。
  // 脚本里没有写死任何人的账号：token 和 UCID 全部来自
  // 「当前使用者自己浏览器」的 im.ke.com cookie，
  // 所以谁登录就是谁的数据。切账号后刷新页面即可切换。
  function refreshIdentity() {
    var who = myUcid();
    var el = ui && ui.root ? ui.root.querySelector('.ir-who') : null;
    if (el) {
      el.textContent = who ? ('当前身份 ' + who) : '未读取到登录身份';
      el.title = who ? '面板里的客户都来自这个账号名下' : '请先在 im.ke.com 登录';
    }
    // 记下当前身份，用来发现「换了账号但没刷新」的情况
    if (who && state.lastUcid && state.lastUcid !== who) {
      state.convs = [];
      state.selected = {};
      setStatus('检测到登录身份已变为 ' + who + '，列表已清空，请重新扫描', true);
    }
    state.lastUcid = who;
    return who;
  }

  // 收到房源页回传的数据后自动填表
  function applyHouse(h) {
    if (!h || !h.code) return;
    if (state.house && state.house.ts === h.ts) return;
    // 房源编号与当前面板里填的不一致时不自动覆盖，避免张冠李戴
    var cur = (ui && ui.body) ? ui.body.querySelector('[data-f="houseCode"]') : null;
    var curCode = cur ? cur.value.trim() : '';
    if (curCode && curCode !== h.code) {
      setStatus('房源页回传的是 ' + h.code + '，与面板里的 ' + curCode + ' 不一致，已忽略', true);
      return;
    }
    state.house = h;
    state.copy = composeCopy(h);
    state.copyEdited = false;
    setStatus('已自动读取房源 ' + h.code + '，字段和文案已填好，可直接改');
    render();
  }

  // 站点是单页应用，路由切换后重新挂载
  var lastHref = location.href;
  setInterval(function () {
    if (location.href !== lastHref) {
      lastHref = location.href;
      setTimeout(function () { if (!document.getElementById('im-rechat-root')) mount(); }, 800);
    }
  }, 1200);

  window.__imRechat = { scan: scan, state: state, pasteHouse: pasteHouse, render: render,
    parseHouseText: parseHouseText, composeCopy: composeCopy, applyHouse: applyHouse };

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', boot);
  } else {
    boot();
  }
})();