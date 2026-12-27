// ==UserScript==
// @name         贝壳客源捞回与推公解除
// @namespace    https://ke.link.lianjia.com/
// @version      1.9.4
// @description  批量把「即将自动推公/即将逾期/即将掉落」的私客捞回（标记无效→共享池转委托），并解除已被推公的合作。扫描核对后直接执行，跑完导出单文件 HTML 看板。执行顺序为先解除系统推公的合作（流程二、三），再捞回掉池客户（流程一）。
// @author       有你真好
// @match        https://ke.link.lianjia.com/customer-infrastructure/customer/page/*
// @grant        none
// @run-at       document-idle
// @noframes
// @updateURL    https://cdn.jsdelivr.net/gh/m16yjq/script@main/贝壳客源捞回与推公解除.user.js
// @downloadURL  https://cdn.jsdelivr.net/gh/m16yjq/script@main/贝壳客源捞回与推公解除.user.js
// ==/UserScript==

/*
 * 网络出口声明：本脚本唯一网络出口是 api()，只允许同源且路径在白名单内的接口：
 *   /customer-infrastructure/pc/customer/  客源列表
 *   /customer/info/                        角色信息
 *   /customer/operate/                     标记无效
 *   /customer/sharePool/                   共享池列表、转委托
 *   /customer-flow/customer/sharePool/     共享池需求页签（detailUrl 兜底）
 *   /customer-flow/pc/coop/invite/         合作解除 / 取消 / 退出
 *   /select/search/                        无效原因字典
 * 不向任何第三方发送数据；结果表在浏览器本地生成、本地下载。
 *
 * 本脚本不含任何账号、Cookie、门店编码、真实客源编号；门店编码运行时取自页面登录人上下文。
 */

(function () {
  'use strict';

  // 同一页面重复注入保护（ScriptCat 重装/热更新时可能出现）
  if (window.__LAOKE_CAT__) return;
  window.__LAOKE_CAT__ = true;

  /* ---- 统一元信息与内置 MD 使用说明 ---- */
  var SCRIPT_VERSION = '1.9.4';
  var SCRIPT_AUTHOR = '有你真好';
  var SCRIPT_UPDATED = '2026年12月27日 16:35';
  function metaLine() {
    return 'v' + SCRIPT_VERSION + ' · 作者：' + SCRIPT_AUTHOR + ' · 更新于 ' + SCRIPT_UPDATED;
  }
  var USAGE_ICON = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAABYAAAAWCAYAAADEtGw7AAADNElEQVR4AbSUSWiTURDHZ977TE2qdavUtrQFixUlFUQRrQjSiwcFQW+KoBdFQfTgviGo4AKCigsuF/WmHvTghiAetLfWirVim2pLVLrbxjRN8t6M81nSNP1SAoIf8zLzZv7v97285VPwn56JwFgEkF/mOKuqtb6/UelvJ5SOX0RFx5QeXqucL/Md51QJQLnMKysjWxJLAUrL/P5zm0A9v0+0+RrZit1kfVuYcA/ZvFtk510mPrpAOc+qHGelwH3SMswDDgDMKQsELh2fU7xzz/SCQCkzaBmCY5oPGJaQxRtMC5cSPyh2nOVSzjAPWESbthcWrl+2qFpNGhjIEI/vzGCCA8xFFcx7x9c84PmIW2uDQa1fvQJMJsfrPf0SgQcZascXPOAqxCpfSwtgNDqqNRL1AkKXtITEY81dohnAU8bm3NgDZkvgtLW5tb/Nym8YMXFS6eb9SjdKHCfJpcyNfwL2p/op7wHXAzT0kOyYKNxBPYB0E3WoTsGudsQrLaAywM2ouR7hscgzzAMOIezbi6rpjtJD91DHTisdeqrxOhPULmY6FATKdwe5L/2sFJ8AbghbezaDKh1XIy5tP4x5V0dm9UWyNWfZ1jwntaGYYNkV4INniCpLmDWL/LXSZgfik49M6wcBQpLKMA9YqhQB6O0CaOwGeF+eh4kVs2bWBCsrfX4ERBF0oOILCI9kptv6AMKSct8lLm3ZwOkqgJJnVtG0goKAIHFk6aER0WoLd+WUyxzGytNxLjCi1v7JxBpjsdFRjkSo5fqJn8hygTkej0f6u3uGY3IL3aOXFJKcZWsRPX9fSqOWC0zDyWT7y2j05YPo0K8XqOwTpSMPERuixrQKxT0c4ryWCwyy3f1h5Jt3gRtvI8avIn5oQjjyaWTT/h0sc8krys9fd6SifPEFhXlHiRbJd3jtbAB3qaWc3VT2dDorH4FAqd9fvYC5YC6RXsI8da6lNYUAU9Mqb5QTLAITiUR6Yp2dDETwGwH6FHbIpZA99AJTGRmXCrN7AQyG4/HbpxKJpqtKm8NaN31FPP8dQErZx7jZnGARmZAxb58aU32S7KRnxgRbjXkjeffkictufwAAAP//GGaOAgAAAAZJREFUAwDIQTM8r8dTxwAAAABJRU5ErkJggg==';
  var USAGE_MD = [
    '# 客源捞回与推公解除 · 使用说明',
    '%META%',
    '',
    '## 功能一览',
    '- **三个流程**：流程一捞回掉池私客（标记无效→共享池转委托）；流程二解除已被推公的合作；流程三解除私客池推公。执行顺序为先二、三，再一。',
    '- **先扫描后执行**：先核对各流程命中人数，点执行前还会弹窗确认一次；执行会真实改动客源，不可撤销。',
    '- **结果看板**：跑完导出单文件 HTML 看板，含各流程成功率、失败原因分布与逐条明细，可离线查看。',
    '- **数据安全**：只调用同源白名单接口，不向第三方发送数据；结果表在浏览器本地生成与下载。',
    '',
    '## 快速开始',
    '1. 在已登录的贝壳客源页面打开，右下角轻点「捞客」悬浮球展开面板（按住可拖动换位置）。',
    '2. 点「① 开始扫描」，核对三个流程的命中人数。',
    '3. 点「② 按扫描结果执行」并再次确认；单条失败不影响其余客户。',
    '4. 点「导出看板 HTML」保存结果。',
    '',
    '## 注意事项',
    '- 执行不可撤销，务必先核对扫描结果；运行期间不要关闭页面。',
    '- 面板下方日志会实时显示每一步与失败原因。'
  ].join('\n');
  function uEsc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c];
    });
  }
  function uInline(s) {
    return uEsc(s).replace(/`([^`]+)`/g, '<code>$1</code>').replace(/\*\*([^*]+)\*\*/g, '<b>$1</b>');
  }
  function renderUsageMD(md) {
    return String(md || '').split(/\r?\n/).map(function (line) {
      if (!line.trim()) return '';
      var h = line.match(/^(#{1,3})\s+(.*)$/);
      if (h) return '<h' + h[1].length + '>' + uInline(h[2]) + '</h' + h[1].length + '>';
      var li = line.match(/^\s*[-*]\s+(.*)$/);
      if (li) return '<div class="u-li">• ' + uInline(li[1]) + '</div>';
      var num = line.match(/^\s*(\d+)\.\s+(.*)$/);
      if (num) return '<div class="u-li">' + num[1] + '. ' + uInline(num[2]) + '</div>';
      return '<p>' + uInline(line) + '</p>';
    }).join('');
  }
  var uBox = null, uTimer = null, uPinned = false, uStyleReady = false;
  function ensureUsageStyle() {
    if (uStyleReady) return;
    uStyleReady = true;
    var st = document.createElement('style');
    st.textContent = [
      '#lk-usage-box{position:fixed;right:24px;bottom:24px;z-index:2147483647;width:min(460px,calc(100vw - 32px));max-height:76vh;overflow:auto;',
      ' background:#fff;color:#1f2937;border:1px solid #e2e8f0;border-radius:12px;box-shadow:0 18px 48px rgba(15,23,42,.22);',
      ' font:13px/1.65 -apple-system,"Microsoft YaHei",sans-serif;display:none}',
      '#lk-usage-box .u-hd{position:sticky;top:0;display:flex;align-items:center;justify-content:space-between;',
      ' padding:10px 16px;background:#f8fafc;border-bottom:1px solid #e2e8f0}',
      '#lk-usage-box .u-hd b{font-size:14px;color:#14263f}',
      '#lk-usage-box .u-close{border:1px solid #e2e8f0;background:#fff;color:#475569;border-radius:6px;padding:3px 10px;font:inherit;font-size:12px;cursor:pointer}',
      '#lk-usage-box .u-bd{padding:14px 16px}',
      '#lk-usage-box h1{font-size:16px;margin:0 0 4px;color:#14263f}',
      '#lk-usage-box h2{font-size:13px;margin:14px 0 6px;color:#1d4ed8;border-bottom:1px dashed #dbe3ec;padding-bottom:4px}',
      '#lk-usage-box p{margin:6px 0;font-size:12px;color:#475569}',
      '#lk-usage-box .u-li{margin:4px 0;font-size:12.5px;color:#334155}',
      '#lk-usage-box code{background:#f1f5f9;color:#1d4ed8;padding:1px 5px;border-radius:4px;font:12px Consolas,monospace}',
      '#lk-usage-box b{color:#14263f}',
      '#lk-cat .lk-hd{flex-wrap:wrap;row-gap:4px}',
      '#lk-cat .lk-meta{font-size:10.5px;font-weight:400;color:#8a94a6;white-space:nowrap;flex-basis:100%;margin-top:-2px}',
      '#lk-cat .lk-hd .lk-usage-btn{box-sizing:border-box;display:inline-flex;align-items:center;justify-content:center;',
      ' width:22px!important;height:22px!important;min-width:22px!important;max-width:22px!important;min-height:22px!important;max-height:22px!important;',
      ' padding:0;border:0;border-radius:50%;background:transparent;background-size:20px 20px;background-repeat:no-repeat;background-position:center;',
      ' margin-left:auto;margin-right:8px;font-size:0!important;line-height:0;color:transparent;cursor:pointer;flex:none;transition:opacity .15s}',
      '#lk-cat .lk-hd .lk-usage-btn:hover,#lk-cat .lk-hd .lk-usage-btn:focus-visible{opacity:.82;outline:none}'
    ].join('');
    (document.head || document.documentElement).appendChild(st);
  }
  ensureUsageStyle();
  function hideUsage() {
    uPinned = false;
    if (uBox) uBox.style.display = 'none';
  }
  function showUsage(pin) {
    ensureUsageStyle();
    if (uTimer) { clearTimeout(uTimer); uTimer = null; }
    if (pin === true) {
      if (uPinned) { hideUsage(); return; }
      uPinned = true;
    }
    if (!uBox) {
      uBox = document.createElement('div');
      uBox.id = 'lk-usage-box';
      uBox.innerHTML = '<div class="u-hd"><b>使用说明</b><button type="button" class="u-close">关闭</button></div><div class="u-bd"></div>';
      document.body.appendChild(uBox);
      uBox.addEventListener('mouseenter', function () { if (uTimer) clearTimeout(uTimer); });
      uBox.addEventListener('mouseleave', function () { if (!uPinned) uTimer = setTimeout(hideUsage, 180); });
      uBox.querySelector('.u-close').addEventListener('click', hideUsage);
      document.addEventListener('keydown', function (e) { if (e.key === 'Escape') hideUsage(); });
    }
    uBox.querySelector('.u-bd').innerHTML = renderUsageMD(USAGE_MD.replace('%META%', metaLine()));
    uBox.style.display = 'block';
  }
  function bindUsageBtn(btn) {
    btn.textContent = '';
    btn.setAttribute('aria-label', '使用说明');
    btn.style.backgroundImage = 'url("' + USAGE_ICON + '")';
    ensureUsageStyle();
    btn.addEventListener('mouseenter', function () { showUsage(false); });
    btn.addEventListener('mouseleave', function () { if (!uPinned) uTimer = setTimeout(hideUsage, 180); });
    btn.addEventListener('click', function (e) { e.stopPropagation(); showUsage(true); });
  }

  var P = {};
  var RUNNING = false;

  var ALLOW_PREFIX = [
    '/customer-infrastructure/pc/customer/',
    '/customer/info/',
    '/customer/operate/',
    '/customer/sharePool/',
    '/customer-flow/customer/sharePool/',
    '/customer-flow/pc/coop/invite/',
    '/select/search/'
  ];

  var CFG = window.__UDL_CONFIG || {};
  var SELF = (window._CURRENT_USER_ || {}).userId;

  function api(path, opt) {
    opt = opt || {};
    if (path.charAt(0) !== '/' || path.slice(0, 2) === '//') {
      return Promise.reject(new Error('非法路径: ' + path));
    }
    var ok = ALLOW_PREFIX.some(function (p) { return path.indexOf(p) === 0; });
    if (!ok) return Promise.reject(new Error('路径不在白名单: ' + path));
    var init = {
      method: opt.method || 'GET',
      credentials: 'include',
      headers: {
        'X-Requested-With': 'XMLHttpRequest',
        Accept: 'application/json',
        'Content-Type': 'application/json',
        Lianjia_BUcid: CFG.ucid || '',
        Lianjia_curWorkCity: CFG.cid || ''
      }
    };
    if (opt.body !== undefined) init.body = JSON.stringify(opt.body);
    return fetch(location.origin + path, init).then(function (r) {
      if (r.status === 401 || r.status === 403) {
        return { code: -401, msg: '登录态失效（HTTP ' + r.status + '），请重新登录后刷新页面' };
      }
      return r.text().then(function (t) {
        try { return JSON.parse(t); }
        catch (e) {
          if (/login\.ke\.com|<html/i.test(t.slice(0, 400))) {
            return { code: -401, msg: '登录态失效，返回了登录页，请重新登录后刷新页面' };
          }
          return { code: -1, msg: '响应解析失败: ' + t.slice(0, 120) };
        }
      });
    });
  }

  // ---------- 核心：列表 / 标记无效 / 共享池 / 合作 ----------

  function qs(obj) {
    return Object.keys(obj)
      .filter(function (k) { return obj[k] !== undefined && obj[k] !== null && obj[k] !== ''; })
      .map(function (k) { return encodeURIComponent(k) + '=' + encodeURIComponent(obj[k]); })
      .join('&');
  }

  function labelsOf(c) {
    return (c.label || []).map(function (l) { return l.labelName; }).filter(Boolean);
  }

  // ---------- 列表 ----------

  var PAGE_SIZE = 50;
  var MAX_PAGES = 60;

  function fetchAll(filter) {
    var all = [];
    var page = 1;
    function step() {
      var q = {
        closedType: 1,
        currentPage: page,
        pageSize: PAGE_SIZE,
        customerType: filter.customerType,
        qiweiCustType: filter.qiweiCustType,
        inviteType: filter.inviteType,
        label: filter.label || undefined
      };
      return api('/customer-infrastructure/pc/customer/listValid?' + qs(q)).then(function (j) {
        if (!j || j.code !== 1 || !j.data) {
          return { list: all, total: all.length, pages: page, err: (j && j.msg) || '返回异常' };
        }
        var list = j.data.list || [];
        all = all.concat(list);
        var total = j.data.totalCount || 0;
        // 服务端标签筛选是分页生效的：必须翻到 list 为空或累计达 total 才停
        if (list.length === 0 || all.length >= total || page >= MAX_PAGES) {
          return { list: all, total: total, pages: page };
        }
        page++;
        return step();
      });
    }
    return step();
  }

  // 三个客源池的筛选条件（互不复用，分开扫）
  function targetFilter(target) {
    if (target === 'coopOrig') return { customerType: 1, inviteType: 1 };
    return { customerType: 0, qiweiCustType: 0 }; // private / privateCoop
  }

  // 兼容旧的 --simulate：某些场景下客户本身没有掉池标签，用「模拟标签」方式扫描同一批客户
  function scan(target, labels) {
    var base = targetFilter(target);
    
    // 逐标签服务端直筛（掉池类标签不在返回的 label 数组里，只能这样命中）
    var jobs = labels.map(function (lb) {
      var f = { customerType: base.customerType, qiweiCustType: base.qiweiCustType, inviteType: base.inviteType, label: lb };
      return fetchAll(f).then(function (r) {
        return { label: lb, source: 'server', items: r.list, total: r.total, err: r.err, pages: r.pages };
      });
    });
    // 同时全量拉一遍，本地标签数组命中也能兜住
    var whole = fetchAll(base).then(function (r) {
      return { label: '*', source: 'local', items: r.list, total: r.total, err: r.err, pages: r.pages };
    });

    return Promise.all(jobs.concat([whole])).then(function (parts) {
      var map = {};
      parts.forEach(function (p) {
        var err = p.err;
        (p.items || []).forEach(function (c) {
          var k = String(c.id);
          if (!map[k]) {
            map[k] = { customerId: c.id, name: c.name, labels: labelsOf(c), matchSource: [], scanErr: err || '' };
          }
          if (p.label !== '*' && map[k].labels.indexOf(p.label) < 0) {
            map[k].labels.push(p.label); // 服务端直筛命中的标签补进展示列
          }
          var tag = p.source + ':' + p.label;
          if (map[k].matchSource.indexOf(tag) < 0) map[k].matchSource.push(tag);
        });
      });

      var rows = Object.keys(map).map(function (k) { return map[k]; }).filter(function (r) {
        var hitLocal = labels.some(function (lb) { return r.labels.indexOf(lb) >= 0; });
        var hitServer = r.matchSource.some(function (s) { return s.indexOf('server:') === 0; });
        return hitLocal || hitServer;
      });
      rows.sort(function (a, b) { return String(a.customerId) < String(b.customerId) ? -1 : 1; });
      return {
        rows: rows,
        scanTotals: parts.map(function (p) {
          return { label: p.label, source: p.source, total: p.total, got: (p.items || []).length, pages: p.pages, err: p.err || '' };
        })
      };
    });
  }

  // ---------- 标记无效 ----------

  function resolveOrg() {
    if (P.orgCode) return Promise.resolve(P.orgCode);
    var u = window._CURRENT_USER_ || {};
    if (u.orgCode) return Promise.resolve(u.orgCode);
    return Promise.resolve(null);
  }

  function pickReason(customerId) {
    return api('/select/search/invalidReason?customerId=' + customerId).then(function (j) {
      if (!j || j.code !== 1 || !j.data) return { ok: false, reason: '无效原因字典获取失败：' + ((j && j.msg) || '') };
      var list = j.data.invalidReason || [];
      var hit = null;
      for (var i = 0; i < list.length; i++) { if (list[i].desc === '暂不考虑') { hit = list[i]; break; } }
      if (!hit) return { ok: false, reason: '原因字典中无「暂不考虑」', list: list };
      // 编码从字典取，不写死：各城市字典可能不同
      return { ok: true, code: String(hit.name), operateType: j.data.operateType };
    });
  }

  function markInvalidOne(customerId) {
    return pickReason(customerId).then(function (dic) {
      if (!dic.ok) return { customerId: customerId, ok: false, msg: dic.reason };
      if (dic.operateType === 1) return { customerId: customerId, ok: false, skipped: true, msg: '该客源标记无效需二次确认（operateType=1），请到详情页人工处理' };
      if (dic.operateType === 3) return { customerId: customerId, ok: false, skipped: true, msg: '该客源已转成交（operateType=3），不标记无效' };
      // body 是扁平参数，包成 {method,params} 会报「无效原因不能为空」
      return api('/customer/operate/setInvalid', {
        method: 'POST',
        body: { customerId: customerId, invalidReason: dic.code, explain: '', type: 2 }
      }).then(function (j) {
        if (j && j.code === 1) return { customerId: customerId, ok: true, msg: '已标记无效，转入共享池' };
        return { customerId: customerId, ok: false, msg: (j && j.msg) || '标记无效失败' };
      });
    });
  }

  // ---------- 共享池转委托 ----------

  function poolList(level, orgCode, page, keyWord) {
    var body = {
      poolLevel: level,
      secondLevelOrgCode: orgCode,
      delegateType: '-1', preHolder: '-1', qiweiCustType: '-1',
      enterReason: '-1', invalidReason: '-1', enterTime: 'unlimited',
      currentPage: page, focusCustomer: '-1', label: '',
      onlineActive: '-1', markCount: '-1', haokeType: '-1', haoyueType: '-1',
      keyWord: keyWord || '', pageSize: PAGE_SIZE
    };
    // 共享池列表必须 POST，GET 会 405
    return api('/customer/sharePool/combine/list', { method: 'POST', body: body });
  }

  function sleep(ms) {
    return new Promise(function (r) { setTimeout(r, ms); });
  }

  function toRow(level, row) {
    return {
      level: level,
      shareId: row.id,
      demandId: row.demandId,
      customerId: row.customerId,
      name: row.name,
      // isPreShare 看 sharedType 或 detailSchema
      isPreShare: !!(row.sharedType === 1 || String(row.detailSchema || '').indexOf('isPreShare=1') >= 0)
    };
  }

  // 单轮查找：预分配池 → 店组 → 门店。
  // 先用编号定向搜（keyWord 支持编号，命中快且不受列表写入延迟影响），
  // 再退回翻页，避免 keyWord 行为变化时漏查。
  function searchRound(orgCode, customerId) {
    var levels = ['predistribution', 'group', 'store'];
    function byLevel(i) {
      if (i >= levels.length) return Promise.resolve(null);
      var level = levels[i];
      return poolList(level, orgCode, 1, String(customerId)).then(function (j) {
        if (j && j.code === 1 && j.data) {
          var list = j.data.list || [];
          var hits = list.filter(function (r) { return String(r.customerId) === String(customerId); });
          if (hits.length) return preferRow(hits.map(function (r) { return toRow(level, r); }));
        }
        return byPage(level, i, 1);
      }, function () { return byLevel(i + 1); });
    }
    function byPage(level, i, page) {
      return poolList(level, orgCode, page, '').then(function (j) {
        if (!j || j.code !== 1 || !j.data) return byLevel(i + 1);
        var list = j.data.list || [];
        var hits = list.filter(function (r) { return String(r.customerId) === String(customerId); });
        if (hits.length) return preferRow(hits.map(function (r) { return toRow(level, r); }));
        var total = j.data.totalCount || 0;
        if (list.length === 0 || page * PAGE_SIZE >= total || page >= MAX_PAGES) return byLevel(i + 1);
        return byPage(level, i, page + 1);
      }, function () { return byLevel(i + 1); });
    }
    return byLevel(0);
  }

  // 共享池有写入延迟：刚标记无效的客户可能几十秒后才出现在池里。
  // 浏览器端单次执行有 30s 上限，所以这里只做「一轮」无等待查找：
  // 先并行拉各池快照，再在快照里找；仍未命中的交给 shell 侧隔一段时间再跑一轮。
  var POOL_WAIT_MS = [];

  function poolSnapshot(orgCode) {
    var levels = ['predistribution', 'group', 'store'];
    var map = {};
    var p = Promise.resolve();
    levels.forEach(function (level) {
      p = p.then(function () { return snapshotLevel(level, orgCode, 1, map); });
    });
    return p.then(function () { return map; });
  }

  function snapshotLevel(level, orgCode, page, map) {
    return poolList(level, orgCode, page, '').then(function (j) {
      if (!j || j.code !== 1 || !j.data) return null;
      var list = j.data.list || [];
      for (var k = 0; k < list.length; k++) {
        var cid = String(list[k].customerId);
        var row = toRow(level, list[k]);
        if (!map[cid] || (row.isPreShare && !map[cid].isPreShare)) map[cid] = row;
      }
      var total = j.data.totalCount || 0;
      if (list.length === 0 || page * PAGE_SIZE >= total || page >= MAX_PAGES) return null;
      return snapshotLevel(level, orgCode, page + 1, map);
    }, function () { return null; });
  }

  // 单轮查找：快照里没有，再用编号定向搜一次（keyWord 支持编号）
  function findInPool(orgCode, customerId, cache) {
    var cid = String(customerId);
    if (cache && cache.rows && cache.rows[cid]) return Promise.resolve(cache.rows[cid]);
    return searchRound(orgCode, customerId).then(function (row) {
      if (row && cache && cache.rows) cache.rows[cid] = row;
      return row;
    });
  }

  // 共享池里同一客户可能有多条需求（各挂一行）。转委托按编号命中时优先选
  // isPreShare 的行（预分配池行才带转委托按钮），否则取第一条。
  function preferRow(rows) {
    if (!rows || !rows.length) return null;
    for (var i = 0; i < rows.length; i++) if (rows[i].isPreShare) return rows[i];
    return rows[0];
  }

  // 客户是否已在私客池（转委托成功 / 已被他人领回 的判定依据）
  // 私客池「非企微客」当前全部编号。
// 注意：标记无效后详情角色接口仍会回传本人 user 信息，不能拿它判断客户是否已在私客池，
// 只能以私客池列表里是否出现为准。
  var PRIVATE_CACHE = null;

  function loadPrivateIds(force) {
    if (PRIVATE_CACHE && !force) return Promise.resolve(PRIVATE_CACHE);
    return fetchAll({ customerType: 0, qiweiCustType: 0 }).then(function (r) {
      var set = {};
      (r.list || []).forEach(function (c) { set[String(c.id)] = true; });
      if (!r.err) PRIVATE_CACHE = set;
      return PRIVATE_CACHE || set;
    });
  }

  function isBackInPrivate(customerId) {
    return loadPrivateIds(true).then(function (set) {
      return !!(set && set[String(customerId)]);
    }, function () { return false; });
  }

  function pickOne(orgCode, customerId, cache) {
    return findInPool(orgCode, customerId, cache).then(function (row) {
      if (!row) {
        // 池里没有时再确认一次：可能共享池还没同步，但客户其实已回到自己私客池
        return loadPrivateIds(false).then(function (set) {
          return !!(set && set[String(customerId)]);
        }).then(function (back) {
          if (back) return { customerId: customerId, ok: true, msg: '客户已在私客池，无需再转委托' };
          return {
            customerId: customerId, ok: false, pending: !P.finalRound,
            msg: '共享池（预分配/店组/门店）中暂未找到该客源'
          };
        });
      }
      if (!row.demandId) return { customerId: customerId, ok: false, msg: '共享池行缺少需求编号，无法转委托', name: row.name };
      var body = {
        shareId: row.shareId,
        demandId: row.demandId,   // demandId 从共享池行取，不去详情页取
        customerId: row.customerId,
        isPreShare: row.isPreShare,
        ignoreWechat: false
      };
      function submit(ignoreWechat) {
        body.ignoreWechat = ignoreWechat;
        return api('/customer/sharePool/combine/pick', { method: 'POST', body: body });
      }
      return submit(false).then(function (j) {
        if (j && j.code === 1) return { customerId: customerId, ok: true, name: row.name, level: row.level, msg: '已转委托，回到私客池' };
        // 5900003 为需二次确认（企微相关），前端会带 ignoreWechat=true 重试
        if (j && Number(j.code) === 5900003) {
          return submit(true).then(function (j2) {
            if (j2 && j2.code === 1) return { customerId: customerId, ok: true, name: row.name, level: row.level, msg: '已转委托（含企微确认），回到私客池' };
            return { customerId: customerId, ok: false, name: row.name, msg: '转委托失败：' + ((j2 && j2.msg) || '未知错误') };
          });
        }
        return { customerId: customerId, ok: false, name: row.name, msg: '转委托失败：' + ((j && j.msg) || '未知错误') };
      });
    });
  }

  function levelName(l) {
    return { predistribution: '预分配池', group: '店组共享池', store: '门店共享池' }[l] || l;
  }

  // ---------- 共享池详情页地址 ----------
  // demandId 一定从池里的行取：一个客户可能有多条需求，池里只挂其中一条。
  // 少见情况下行里没有 demandId，退回 demandTabInfo（仅对已在池的客户有效）。
  function demandIdFromTab(customerId) {
    return api('/customer-flow/customer/sharePool/combine/demandTabInfo?customerId=' + customerId).then(function (j) {
      var d = (j && j.data) || {};
      var keys = ['buyHouseDemand', 'rentHouseDemand', 'businessDemand'];
      for (var i = 0; i < keys.length; i++) {
        var node = d[keys[i]];
        if (node && node.demandIdList && node.demandIdList.length) return String(node.demandIdList[0]);
      }
      return null;
    }, function () { return null; });
  }

  function detailUrlOf(orgCode, customerId) {
    return findInPool(orgCode, customerId, null).then(function (row) {
      if (row && row.demandId) {
        return {
          customerId: customerId, ok: true, name: row.name, level: row.level,
          demandId: row.demandId,
          url: location.origin + '/customer-infrastructure/customer/page/share/detail?customerId=' + customerId +
            '&isPreShare=' + (row.isPreShare ? 1 : 0) + '&demandId=' + row.demandId
        };
      }
      return demandIdFromTab(customerId).then(function (did) {
        if (!did) return { customerId: customerId, ok: false, msg: '共享池中未找到该客源，取不到需求编号' };
        return {
          customerId: customerId, ok: true, name: row ? row.name : '', level: row ? row.level : '',
          demandId: did,
          url: location.origin + '/customer-infrastructure/customer/page/share/detail?customerId=' + customerId +
            '&isPreShare=1&demandId=' + did
        };
      });
    });
  }

  // ---------- 合作解除 / 取消 ----------

  function roleInfo(customerId) {
    return api('/customer/info/getRoleInfo?customerId=' + customerId + '&roleType=10&isInvalid=0').then(function (j) {
      if (!j || j.code !== 1 || !j.data) {
        var msg = (j && j.msg) || '角色信息获取失败';
        return { ok: false, noCoop: /暂无角色|没有找到/.test(msg), msg: msg };
      }
      return { ok: true, data: j.data };
    });
  }

  // 本人身份依次判定：self → brokerUid 匹配 → 角色描述
  function myCoopRole(d) {
    var list = d.postCoopDetails || [];
    var mine = null;
    for (var i = 0; i < list.length; i++) {
      var x = list[i];
      if (x.self === true || (SELF && String(x.brokerUid) === String(SELF))) { mine = x; break; }
    }
    var desc = mine ? (mine.stakeHolderTypeDesc || '') : (d.stakeHolderTypeDesc || '');
    if (!mine && !desc) {
      for (var k = 0; k < list.length; k++) { desc = list[k].stakeHolderTypeDesc || ''; if (desc) break; }
    }
    if (desc.indexOf('合作人') >= 0) return { role: 'partner', detailId: mine ? (mine.postCoopDetailId || '') : '' };
    return { role: 'originator', detailId: '' };
  }

  function relieveOne(customerId, kind) {
    return roleInfo(customerId).then(function (ri) {
      if (!ri.ok) {
        return { customerId: customerId, ok: false, msg: ri.noCoop ? '该客源当前无进行中的合作，无需处理' : ri.msg };
      }
      var d = ri.data;
      var coopId = d.postCooperationId;
      if (!coopId) {
        var details = d.postCoopDetails || [];
        for (var i = 0; i < details.length; i++) { if (details[i].postCooperationId) { coopId = details[i].postCooperationId; break; } }
      }
      if (!coopId) return { customerId: customerId, ok: false, msg: '无进行中的合作（postCooperationId 为空）' };

      var type, viewType, detailId, label;
      if (kind === 'privateCoop') {
        // 流程三：私客池「合作取消」→ 选「是」
        type = 1; viewType = 0; detailId = ''; label = '合作取消';
      } else {
        // 流程二：合作客「合作解除」
        var mr = myCoopRole(d);
        if (mr.role === 'partner') {
          type = 5; viewType = 1; detailId = mr.detailId; label = '退出合作';
          if (!detailId) return { customerId: customerId, ok: false, msg: '未取到合作明细编号，无法退出合作' };
        } else {
          type = 2; viewType = 0; detailId = ''; label = '合作解除';
        }
      }
      var url = '/customer-flow/pc/coop/invite/operateConfirm?' + qs({
        customerId: customerId,
        postCoopId: coopId,
        postCoopDetailId: detailId,
        type: type,
        viewType: viewType
      });
      return api(url).then(function (j) {
        if (j && j.code === 1) return { customerId: customerId, ok: true, msg: label + '成功' };
        var m = (j && j.msg) || '未知错误';
        if (/没有正在进行的合作/.test(m)) m = '没有正在进行的合作（可能已被系统处理或身份不匹配）';
        return { customerId: customerId, ok: false, msg: label + '失败：' + m };
      });
    });
  }

  // ---------- 批量执行：单条失败不中断 ----------

  function runEach(ids, fn) {
    var results = [];
    function step(i) {
      if (i >= ids.length) return Promise.resolve(results);
      return fn(ids[i]).then(function (r) {
        results.push(r);
        return step(i + 1);
      }, function (e) {
        results.push({ customerId: ids[i], ok: false, msg: '异常：' + (e && e.message ? e.message : e) });
        return step(i + 1);
      });
    }
    return step(0);
  }



// ---------- 面板 ----------

  var CSS = [
    '#lk-cat{position:fixed;right:18px;bottom:18px;z-index:2147483000;font:13px/1.5 -apple-system,"PingFang SC","Microsoft YaHei",sans-serif;color:#1f2329}',
    '#lk-cat *{box-sizing:border-box}',
    '#lk-cat .lk-btn{display:inline-flex;align-items:center;justify-content:center;height:32px;padding:0 14px;border-radius:6px;border:1px solid #d0d5dc;background:#fff;color:#1f2329;cursor:pointer;font-size:13px}',
    '#lk-cat .lk-btn:hover{border-color:#8a94a6}',
    '#lk-cat .lk-btn.primary{background:#3370ff;border-color:#3370ff;color:#fff}',
    '#lk-cat .lk-btn.primary:hover{background:#245bdb}',
    '#lk-cat .lk-btn.danger{background:#f54a45;border-color:#f54a45;color:#fff}',
    '#lk-cat .lk-btn:disabled{opacity:.45;cursor:not-allowed}',
    '#lk-cat .lk-fab{box-shadow:0 6px 20px rgba(31,35,41,.18);cursor:grab;touch-action:none;user-select:none}',
    '#lk-cat .lk-box{width:440px;max-height:76vh;display:flex;flex-direction:column;background:#fff;border-radius:10px;box-shadow:0 12px 40px rgba(31,35,41,.22);overflow:hidden}',
    '#lk-cat .lk-hd{display:flex;align-items:center;justify-content:space-between;padding:12px 14px;border-bottom:1px solid #eef0f3;font-weight:600}',
    '#lk-cat .lk-hd .lk-x{cursor:pointer;color:#8a94a6;font-size:18px;line-height:1;padding:0 4px}',
    '#lk-cat .lk-bd{padding:12px 14px;overflow:auto}',
    '#lk-cat .lk-row{display:flex;gap:8px;align-items:center;flex-wrap:wrap;margin-bottom:10px}',
    '#lk-cat .lk-flow{border:1px solid #eef0f3;border-radius:8px;padding:8px 10px;margin-bottom:8px;font-size:12px;color:#646a73}',
    '#lk-cat .lk-flow b{color:#1f2329;font-size:13px}',
    '#lk-cat .lk-flow .lk-st{margin-top:2px}',
    '#lk-cat .lk-ok{color:#2ea121}',
    '#lk-cat .lk-bad{color:#f54a45}',
    '#lk-cat .lk-warn{color:#d25f00}',
    '#lk-cat .lk-status{font-size:12px;color:#646a73;background:#f7f8fa;border-radius:6px;padding:6px 10px;margin-bottom:8px;line-height:1.5}',
    '#lk-cat .lk-status.lk-ok{color:#2ea121;background:#e8f7e6}',
    '#lk-cat .lk-status.lk-warn{color:#d25f00;background:#fff7e8}',
    '#lk-cat .lk-tip{font-size:12px;color:#8a94a6;line-height:1.6}',
    '#lk-cat .lk-log{margin-top:6px;max-height:180px;overflow:auto;font-size:12px;color:#646a73;white-space:pre-wrap}',
    '#lk-cat .lk-ft{display:flex;gap:8px;justify-content:flex-end;padding:10px 14px;border-top:1px solid #eef0f3;background:#fafbfc}'
  ].join('\n');

  var state = {
    step: 'idle',       // idle | scanning | scanned | running | done
    runState: 'idle',   // idle | scanning | scanned | running | done（流程框只认这个）
    currentFlow: 0,     // 执行中当前正在走哪个流程
    flows: {
      1: { label: '流程一 捞客', total: 0, done: 0, ok: 0, bad: 0 },
      2: { label: '流程二 合作客解除', total: 0, done: 0, ok: 0, bad: 0 },
      3: { label: '流程三 私客池推公解除', total: 0, done: 0, ok: 0, bad: 0 }
    },
    found: { 1: null, 2: null, 3: null },   // 扫描结果
    results: [],        // [(flow, customerId, name, labels, act, err)]
    logs: []
  };

  var el = {};
  var MERGED = {}; // key = flow:customerId，标记无效与转委托合并成一行

  function h(tag, cls, text) {
    var n = document.createElement(tag);
    if (cls) n.className = cls;
    if (text != null) n.textContent = text;
    return n;
  }

  function log(msg) {
    var t = new Date();
    var ts = ('0' + t.getHours()).slice(-2) + ':' + ('0' + t.getMinutes()).slice(-2) + ':' + ('0' + t.getSeconds()).slice(-2);
    state.logs.push('[' + ts + '] ' + msg);
    if (state.logs.length > 200) state.logs.shift();
    if (el.log) {
      el.log.textContent = state.logs.join('\n');
      el.log.scrollTop = el.log.scrollHeight;
    }
  }

  function buildPanel() {
    var style = document.createElement('style');
    style.textContent = CSS;
    document.head.appendChild(style);

    var root = h('div', ''); root.id = 'lk-cat';

    // 收起态：一个悬浮球（可拖动；按住拖走换位置，轻点不移动则展开面板）
    var fab = h('button', 'lk-btn primary lk-fab', '捞客');
    el.collapsed = fab;
    var dragMoved = false;
    fab.addEventListener('pointerdown', function (e) {
      if (e.button !== 0) return;
      var startX = e.clientX, startY = e.clientY;
      var offX = e.clientX - fab.getBoundingClientRect().left;
      var offY = e.clientY - fab.getBoundingClientRect().top;
      var moved = false;
      dragMoved = false;
      function onMove(ev) {
        if (!moved && Math.abs(ev.clientX - startX) < 4 && Math.abs(ev.clientY - startY) < 4) return;
        if (!moved) { moved = true; dragMoved = true; fab.style.position = 'fixed'; fab.style.right = 'auto'; fab.style.bottom = 'auto'; }
        var nx = Math.max(0, Math.min(ev.clientX - offX, window.innerWidth - fab.offsetWidth));
        var ny = Math.max(0, Math.min(ev.clientY - offY, window.innerHeight - fab.offsetHeight));
        fab.style.left = nx + 'px';
        fab.style.top = ny + 'px';
        if (ev.cancelable) ev.preventDefault();
      }
      function onUp() {
        document.removeEventListener('pointermove', onMove);
        document.removeEventListener('pointerup', onUp);
        if (moved) {
          try { localStorage.setItem('laoke_fab_pos', JSON.stringify({ l: parseInt(fab.style.left, 10), t: parseInt(fab.style.top, 10) })); } catch (err) { /* 忽略 */ }
        }
      }
      document.addEventListener('pointermove', onMove);
      document.addEventListener('pointerup', onUp);
    });
    fab.onclick = function () {
      if (dragMoved) { dragMoved = false; return; }   // 拖动结束的松手不展开面板
      el.collapsed.style.display = 'none';
      el.box.style.display = 'flex';
    };

    var box = h('div', 'lk-box');

    var hd = h('div', 'lk-hd');
    hd.appendChild(h('span', '', '客源捞回与推公解除'));
    var usageBtn = h('button', 'lk-usage-btn', '?');
    usageBtn.type = 'button';
    usageBtn.title = '使用说明（悬停查看、点击固定）';
    bindUsageBtn(usageBtn);
    hd.appendChild(usageBtn);
    hd.appendChild(h('span', 'lk-meta', metaLine()));
    var x = h('span', 'lk-x', '×');
    x.onclick = function () { box.style.display = 'none'; fab.style.display = 'inline-flex'; };
    hd.appendChild(x);

    var bd = h('div', 'lk-bd');

    el.status = h('div', 'lk-status', '未开始');
    bd.appendChild(el.status);

    // 三个流程状态
    [1, 2, 3].forEach(function (i) {
      var f = h('div', 'lk-flow');
      f.appendChild(h('b', '', state.flows[i].label));
      var st = h('div', 'lk-st', '未开始');
      f.appendChild(st);
      state.flows[i].el = st;
      el.flowEls = el.flowEls || {};
      el.flowEls[i] = st;
      bd.appendChild(f);
    });

    // 操作按钮
    var actRow = h('div', 'lk-row');
    el.btnScan = h('button', 'lk-btn primary', '① 开始扫描');
    el.btnRun = h('button', 'lk-btn', '② 按扫描结果执行');
    el.btnExport = h('button', 'lk-btn', '导出看板 HTML');
    el.btnRun.disabled = true;
    el.btnExport.disabled = true;
    el.btnScan.onclick = onScan;
    el.btnRun.onclick = onRun;
    el.btnExport.onclick = onExport;
    actRow.appendChild(el.btnScan);
    actRow.appendChild(el.btnRun);
    actRow.appendChild(el.btnExport);
    bd.appendChild(actRow);

    bd.appendChild(h('div', 'lk-tip',
      '扫描完成后先核对三个流程的命中人数，点「执行」会真实标记无效并转委托，不可撤销；执行前会再弹窗确认一次；单条失败不影响其余客户。'));
    el.log = h('div', 'lk-log');
    bd.appendChild(el.log);

    var ft = h('div', 'lk-ft');
    var close = h('button', 'lk-btn', '关闭');
    close.onclick = function () { box.style.display = 'none'; fab.style.display = 'inline-flex'; };
    ft.appendChild(close);

    box.appendChild(hd);
    box.appendChild(bd);
    box.appendChild(ft);
    box.style.display = 'none';

    root.appendChild(box);
    root.appendChild(fab);
    document.body.appendChild(root);

    el.box = box;
    el.root = root;

    // 恢复上次拖动的位置（超出屏幕时贴边收回）
    try {
      var pos = JSON.parse(localStorage.getItem('laoke_fab_pos') || 'null');
      if (pos && isFinite(pos.l) && isFinite(pos.t)) {
        fab.style.position = 'fixed';
        fab.style.left = Math.max(0, Math.min(pos.l, window.innerWidth - fab.offsetWidth)) + 'px';
        fab.style.top = Math.max(0, Math.min(pos.t, window.innerHeight - fab.offsetHeight)) + 'px';
        fab.style.right = 'auto';
        fab.style.bottom = 'auto';
      }
    } catch (e) { /* 忽略 */ }
  }

  // 流程框状态只认 runState：
  //   扫描后只显示命中数（灰），不给「成功」；
  //   执行中只显示进度（橙），不给「成功」/绿色；
  //   只有 runState === 'done'（全部流程走完、可导看板之后）才显示「成功 N」，才算完成。
  // 面板顶部总状态：明确告诉用户现在走到哪一步、能不能关页面
  function renderStatus() {
    if (!el.status) return;
    var rs = state.runState;
    var txt = '', cls = 'lk-status';
    if (rs === 'idle') { txt = '未开始：先点「开始扫描」'; }
    else if (rs === 'scanning') { txt = '扫描中…请稍候，不要关页面'; cls += ' lk-warn'; }
    else if (rs === 'scanned') { txt = '扫描完成，尚未执行：核对命中人数后点「按扫描结果执行」'; cls += ' lk-warn'; }
    else if (rs === 'running') { txt = '执行中，请勿关闭页面或刷新：当前 ' + (state.currentFlow ? (state.flows[state.currentFlow].label || '') : '…') + '，全部走完才算完成'; cls += ' lk-warn'; }
    else if (rs === 'done') { txt = '✓ 全部完成（可导出看板，也可以关闭页面）'; cls += ' lk-ok'; }
    else { txt = '未开始'; }
    el.status.textContent = txt;
    el.status.className = cls;
  }

  function renderFlow(i) {
    var f = state.flows[i];
    var parts = [];
    var rs = state.runState;
    if (rs === 'done') {
      // 全部完成：展示最终结果
      if (state.found[i] || f.total) parts.push('命中 ' + f.total + ' 位');
      if (f.done) parts.push('已处理 ' + f.done + '/' + f.total);
      if (f.ok) parts.push('成功 ' + f.ok);
      if (f.bad) parts.push('有问题 ' + f.bad);
      f.el.textContent = parts.length ? parts.join(' · ') : '无需处理';
      f.el.className = 'lk-st' + (f.bad ? ' lk-bad' : (f.ok ? ' lk-ok' : ''));
      return;
    }
    if (rs === 'scanning') {
      f.el.textContent = '扫描中…';
      f.el.className = 'lk-st lk-warn';
      return;
    }
    if (rs === 'running') {
      var active = state.currentFlow === i;
      if (!state.found[i] || !state.found[i].length) {
        f.el.textContent = '未命中，已跳过';
        f.el.className = 'lk-st';
        return;
      }
      if (active) {
        parts.push('处理中 ' + f.done + '/' + f.total);
        if (f.bad) parts.push('有问题 ' + f.bad);
        f.el.textContent = parts.join(' · ') + '（未完成）';
        f.el.className = 'lk-st lk-warn';
      } else {
        // 还没轮到 / 已走过但全局未结束：不显示成功
        f.el.textContent = '命中 ' + f.total + ' 位 · 待处理';
        f.el.className = 'lk-st';
      }
      return;
    }
    // idle / scanned：只展示命中，不出现成功
    if (state.found[i] && f.total) {
      f.el.textContent = '命中 ' + f.total + ' 位 · 待执行';
      f.el.className = 'lk-st';
    } else if (state.found[i]) {
      f.el.textContent = '未命中（命中 0 位）';
      f.el.className = 'lk-st';
    } else {
      f.el.textContent = '未开始';
      f.el.className = 'lk-st';
    }
  }
  function paintFlows() { [1, 2, 3].forEach(renderFlow); }

  function busy(on) {
    RUNNING = on;
    renderStatus();
    el.btnScan.disabled = on;
    el.btnRun.disabled = on || !state.found[1] && !state.found[2] && !state.found[3];
    el.btnExport.disabled = on || state.runState !== 'done' || !state.results.length;
  }

  // ---------- 扫描 ----------

  var LABELS = {
    1: ['即将自动推公', '即将逾期', '即将掉落'],
    2: ['系统推公'],
    3: ['系统推公']
  };
  var TARGETS = { 1: 'private', 2: 'coopOrig', 3: 'privateCoop' };

  function onScan() {
    if (RUNNING) return;
    busy(true);
    state.results = [];
    state.runState = 'scanning';
    state.currentFlow = 0;
    [1, 2, 3].forEach(function (i) { state.found[i] = null; state.flows[i] = { label: state.flows[i].label, total: 0, done: 0, ok: 0, bad: 0, el: state.flows[i].el }; });
    paintFlows();
    log('开始扫描三个客源池…');
    var SCAN_ERR = [];
    var i = 1;
    function next() {
      if (i > 3) {
        var failed = SCAN_ERR.filter(Boolean);
        if (failed.length === 3) {
          state.runState = 'idle';
          paintFlows();
          log('扫描失败：' + failed[0] + '。未命中任何客户，不要把这次结果当成「没有要捞的客户」。');
          busy(false);
          return;
        }
        var t = (state.found[1] || []).length + (state.found[2] || []).length + (state.found[3] || []).length;
        log(t ? '扫描完成，共命中 ' + t + ' 位客户。确认无误后点「按扫描结果执行」。' : '扫描完成，三个流程均未匹配到客户。');
        if (failed.length) log('注意：有 ' + failed.length + ' 个流程扫描失败，结果可能不完整。');
        state.runState = 'scanned';
        paintFlows();
        [1, 2, 3].forEach(function (i) { if (SCAN_ERR[i]) { state.flows[i].el.textContent = '扫描失败：' + SCAN_ERR[i]; state.flows[i].el.className = 'lk-st lk-bad'; } });
        busy(false);
        return;
      }
      var flow = i;
      P = { mode: 'scan', target: TARGETS[flow], labels: LABELS[flow] };
      log(state.flows[flow].label + '：扫描中…');
      scan(TARGETS[flow], LABELS[flow]).then(function (r) {
        // 登录态失效时扫描会“成功返回但一条都没有”，必须拦下来，不能当成 0 命中
        var dead = (r.scanTotals || []).some(function (t) { return t && t.err && /登录态失效/.test(t.err); });
        if (dead) {
          log(state.flows[flow].label + '：扫描失败 — 登录态失效，请重新登录并刷新页面后再扫描');
          SCAN_ERR[flow] = '登录态失效';
          state.found[flow] = [];
        } else {
          state.found[flow] = r.rows || [];
          state.flows[flow].total = (r.rows || []).length;
          // 扫描期间单个流程已扫完：直接显示结果，不留「扫描中…」
          if (state.flows[flow].total) {
            state.flows[flow].el.textContent = '命中 ' + state.flows[flow].total + ' 位';
            state.flows[flow].el.className = 'lk-st';
          } else {
            state.flows[flow].el.textContent = '未命中（命中 0 位）';
            state.flows[flow].el.className = 'lk-st';
          }
          log(state.flows[flow].label + '：命中 ' + state.flows[flow].total + ' 位客户');
        }
        i++; next();
      }, function (e) {
        var m = e && e.message ? e.message : e;
        log(state.flows[flow].label + '：扫描异常 — ' + m);
        SCAN_ERR[flow] = m;
        state.found[flow] = [];
        i++; next();
      });
    }
    next();
  }

  // ---------- 执行 ----------

  function onRun() {
    if (RUNNING) return;
    var ids1 = (state.found[1] || []).map(function (r) { return String(r.customerId); });
    var ids2 = (state.found[2] || []).map(function (r) { return String(r.customerId); });
    var ids3 = (state.found[3] || []).map(function (r) { return String(r.customerId); });
    if (!ids1.length && !ids2.length && !ids3.length) return;

    {
      var tip = '即将执行：流程一 ' + ids1.length + ' 位、流程二 ' + ids2.length + ' 位、流程三 ' + ids3.length + ' 位。\n\n执行顺序：先流程二、流程三解除系统推公的合作，再流程一标记无效并转委托。\n\n标记无效和转委托不可撤销，确定继续？';
      if (!window.confirm(tip)) { log('已取消执行'); return; }
    }

    busy(true);
    state.results = [];
    MERGED = {};
    state.runState = 'running';
    state.currentFlow = 0;
    [1, 2, 3].forEach(function (i) { state.flows[i].done = 0; state.flows[i].ok = 0; state.flows[i].bad = 0; });
    paintFlows();
    log('开始执行…');

    var nameOf = {}, labelOf = {};
    [1, 2, 3].forEach(function (f) {
      (state.found[f] || []).forEach(function (r) {
        nameOf[String(r.customerId)] = r.name || '';
        labelOf[String(r.customerId)] = (r.labels || []).join('/');
      });
    });

    function record(flow, ops) {
      (ops || []).forEach(function (o) {
        var cid = String(o.customerId);
        var ok = !!o.ok;
        var msg = o.msg || '';
        // 流程一先标记无效、再转委托，同一位客户会回两条：合并成一行
        var key = flow + ':' + cid;
        var cell = MERGED[key];
        if (!cell) {
          cell = MERGED[key] = { flow: flow, customerId: cid, name: o.name || nameOf[cid] || '', labels: labelOf[cid] || '', oks: [], bad: '' };
          state.results.push(cell);
        }
        if (!cell.name && o.name) cell.name = o.name;
        if (ok) cell.oks.push(msg);
        else if (!cell.bad) cell.bad = o.skipped ? '已跳过：' + msg : msg;
        var f = state.flows[flow];
        f.done = Object.keys(MERGED).filter(function (k) { return MERGED[k].flow === flow; }).length;
        f.ok = Object.keys(MERGED).filter(function (k) { return MERGED[k].flow === flow && MERGED[k].oks.length && !MERGED[k].bad; }).length;
        f.bad = Object.keys(MERGED).filter(function (k) { return MERGED[k].flow === flow && MERGED[k].bad; }).length;
      });
      paintFlows();
    }

    var chain = Promise.resolve();

    // 执行顺序：先解除「系统推公」的合作（流程二、流程三），再走流程一捞客。
    // 理由：客户身上同时挂着系统推公和掉池标签时，不先解除合作就直接标记无效，
    // 合作还在、推公没取消，客户会被推走。所以流程二/三放前面。

    // 流程二：合作客合作解除
    chain = chain.then(function () {
      if (!ids2.length) { log('流程二：未匹配到客户，已跳过'); return; }
      state.currentFlow = 2; paintFlows();
      P = { mode: 'relieveCoop', kind: 'coopOrig', customerIds: ids2 };
      log('流程二：合作解除 ' + ids2.length + ' 位…');
      return runEach(ids2, function (id) { return relieveOne(id, 'coopOrig'); }).then(function (ops) { record(2, ops); });
    });

    // 流程三：私客池合作取消
    chain = chain.then(function () {
      if (!ids3.length) { log('流程三：未匹配到客户，已跳过'); return; }
      state.currentFlow = 3; paintFlows();
      P = { mode: 'relieveCoop', kind: 'privateCoop', customerIds: ids3 };
      log('流程三：合作取消 ' + ids3.length + ' 位…');
      return runEach(ids3, function (id) { return relieveOne(id, 'privateCoop'); }).then(function (ops) {
        record(3, ops);
        // 解除/取消动作是异步生效的：合作还在时标记无效，客户仍会被推公。
        // 这里再逐个确认合作是否已解除，没解除的等到下一轮（最多约 15 秒）。
        return confirmCoopCleared(ids2.concat(ids3)).then(function (left) {
          if (left.length) log('仍有 ' + left.length + ' 位客户的合作未解除，流程一暂缓处理这些客户，避免标记无效后继续被推公。');
          return left;
        });
      });
    });

    // 流程一：标记无效 → 共享池转委托
    chain = chain.then(function (leftOver) {
      ids1 = ids1.filter(function (id) { return (leftOver || []).indexOf(id) < 0; });
      if (!ids1.length) { log('流程一：未匹配到客户，已跳过'); return; }
      [2, 3].forEach(function (n) { if (state.currentFlow === n) state.flows[n].done = state.flows[n].total; });
      state.currentFlow = 1; paintFlows();
      P = { mode: 'markInvalid', customerIds: ids1 };
      log('流程一：标记无效 ' + ids1.length + ' 位…');
      return fn_markInvalidMany(ids1).then(function (ops) {
        record(1, ops);
        P = { mode: 'pickFromPool', customerIds: ids1 };
        log('流程一：共享池转委托…');
        return pickWithRetry(ids1).then(function (ops2) { record(1, ops2); });
      });
    });

    return chain.then(function () {
      state.currentFlow = 0;
      state.runState = 'done';        // 到这里才算全部完成
      paintFlows();
      // 重新归并 ok/bad 数字，供最终展示
      [1, 2, 3].forEach(function (i) {
        var ks = Object.keys(MERGED).filter(function (k) { return MERGED[k].flow === i; });
        state.flows[i].done = ks.length;
        state.flows[i].ok = ks.filter(function (k) { return MERGED[k].oks.length && !MERGED[k].bad; }).length;
        state.flows[i].bad = ks.filter(function (k) { return !!MERGED[k].bad; }).length;
      });
      paintFlows();
      log('全部完成，可点「导出看板 HTML」。');
      busy(false);
    }, function (e) {
      state.runState = 'idle';
      paintFlows();
      log('执行中断：' + (e && e.message ? e.message : e));
      busy(false);
    });
  }

  // 合作解除后逐个复查：roleInfo 取不到进行中的合作才算解除完成
  function confirmCoopCleared(ids) {
    var left = [];
    var i = 0;
    function step() {
      if (i >= ids.length) return Promise.resolve(left);
      var id = ids[i++];
      return roleInfo(id).then(function (ri) {
        var d = ri.data || {};
        var coopId = d.postCooperationId;
        if (!coopId) {
          var details = d.postCoopDetails || [];
          for (var k = 0; k < details.length; k++) { if (details[k].postCooperationId) { coopId = details[k].postCooperationId; break; } }
        }
        if (ri.ok && coopId) left.push(id);
        return sleep(600).then(step);
      }, function () { return sleep(600).then(step); });
    }
    return step();
  }

  function fn_markInvalidMany(ids) {
    return runEach(ids, markInvalidOne);
  }

  // 转委托需要重试：共享池对刚标记无效的客户有写入延迟。
  // 第一轮找不到的记为 pending，隔 8 秒重跑，最多五轮，最后一轮判失败。
  function pickWithRetry(ids) {
    var MERGE = {};
    PRIVATE_CACHE = null;
    function round(list, isFinal) {
      return poolSnapshotCurrent().then(function (map) {
        var cache = { rows: map || {} };
        P.finalRound = isFinal;
        return runEach(list, function (id) { return pickOne(P.orgCode || orgOf(), id, cache); });
      }).then(function (ops) {
        ops.forEach(function (o) { MERGE[String(o.customerId)] = o; });
        var pend = ops.filter(function (o) { return o.pending; }).map(function (o) { return String(o.customerId); });
        if (!pend.length || isFinal) return Object.keys(MERGE).map(function (k) { return MERGE[k]; });
        log('转委托：' + pend.length + ' 位客户暂未出现在共享池，8 秒后重试…');
        return new Promise(function (r) { setTimeout(r, 8000); }).then(function () { return round(pend, ++tries >= MAX_TRIES); });
      });
    }
    var tries = 1;
    var MAX_TRIES = 5;
    return resolveOrg().then(function (org) {
      P.orgCode = org;
      if (!org) throw new Error('未能取得当前登录人的门店编码，请刷新页面后重试');
      return round(ids, false);
    });
  }

  function orgOf() { return (window._CURRENT_USER_ || {}).orgCode || null; }
  function poolSnapshotCurrent() { return poolSnapshot(orgOf()); }

// ---------- 导出 HTML 看板 ----------

  var FLOW_TITLE = { 1: '流程一 捞客', 2: '流程二 合作客解除', 3: '流程三 私客池推公解除' };
  var FLOW_DESC = {
    1: '私客·非企微客，命中掉池标签 → 标记无效 → 共享池转委托',
    2: '合作客·我发起，系统推公 → 合作解除',
    3: '私客·非企微客，系统推公 → 合作取消'
  };

  function esc(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

  function pad(n) { return ('0' + n).slice(-2); }

  function stampText(d) {
    return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()) + ' ' +
      pad(d.getHours()) + ':' + pad(d.getMinutes());
  }

  // 归并成「一位客户一行」，与面板显示一致
  function normRows() {
    return state.results.slice().sort(function (a, b) { return a.flow - b.flow; }).map(function (r) {
      var act = r.oks.length ? (r.bad ? '部分成功' : '成功') : '失败';
      return {
        flow: r.flow,
        title: FLOW_TITLE[r.flow],
        customerId: r.customerId,
        name: r.name,
        labels: r.labels,
        action: act,
        detail: r.oks.join('；') || (r.bad || ''),
        err: r.bad || ''
      };
    });
  }

  function summarize(rows) {
    var out = {};
    [1, 2, 3].forEach(function (f) {
      var mine = rows.filter(function (r) { return r.flow === f; });
      out[f] = {
        total: mine.length,
        ok: mine.filter(function (r) { return r.action === '成功'; }).length,
        partial: mine.filter(function (r) { return r.action === '部分成功'; }).length,
        bad: mine.filter(function (r) { return r.action === '失败'; }).length
      };
    });
    return out;
  }

  // 失败原因归类：把具体编号/文案收敛成可统计的类型，便于看出共性
  function reasonBucket(msg) {
    var m = String(msg || '');
    if (!m) return '';
    if (/登录态失效/.test(m)) return '登录态失效';
    if (/进行中的合作|暂无角色|无需处理/.test(m)) return '无进行中的合作';
    if (/不是该合作客的维护人|无权限/.test(m)) return '权限不足';
    if (/共享池.*未找到|已被他人领走/.test(m)) return '共享池中未找到';
    if (/缺少需求编号/.test(m)) return '需求编号缺失';
    if (/二次确认/.test(m)) return '需人工在页面处理';
    if (/已跳过/.test(m)) return '已跳过';
    return m.slice(0, 18);
  }

  function bars(data, key) {
    var max = Math.max.apply(null, data.map(function (d) { return d[key]; }).concat([1]));
    return data.map(function (d) {
      var pct = Math.round((d[key] / max) * 100);
      return '<div class="bar"><span class="bl">' + esc(d.label) + '</span>' +
        '<span class="bt"><i style="width:' + pct + '%"></i></span>' +
        '<span class="bv">' + d[key] + '</span></div>';
    }).join('');
  }

  function buildHtml(rows) {
    var now = new Date();
    var sum = summarize(rows);
    var total = rows.length;
    var okAll = 0, badAll = 0, partialAll = 0;
    [1, 2, 3].forEach(function (f) { okAll += sum[f].ok; badAll += sum[f].bad; partialAll += sum[f].partial; });

    var flowData = [1, 2, 3].map(function (f) {
      return { label: FLOW_TITLE[f], total: sum[f].total, ok: sum[f].ok, bad: sum[f].bad + sum[f].partial };
    });
    var flowRows = [1, 2, 3].map(function (f) {
      var s = sum[f];
      var rate = s.total ? Math.round((s.ok / s.total) * 100) : 0;
      return '<tr><td class="l"><b>' + esc(FLOW_TITLE[f]) + '</b><div class="sub">' + esc(FLOW_DESC[f]) + '</div></td>' +
        '<td>' + s.total + '</td><td class="ok">' + s.ok + '</td>' +
        '<td class="' + (s.partial ? 'warn' : '') + '">' + s.partial + '</td>' +
        '<td class="' + (s.bad ? 'bad' : '') + '">' + s.bad + '</td>' +
        '<td><div class="mini"><i style="width:' + rate + '%"></i></div>' + rate + '%</td></tr>';
    }).join('');

    // 失败原因分布
    var reasonMap = {};
    rows.forEach(function (r) {
      if (!r.err) return;
      var k = reasonBucket(r.err);
      reasonMap[k] = (reasonMap[k] || 0) + 1;
    });
    var reasonList = Object.keys(reasonMap).map(function (k) { return { label: k, v: reasonMap[k] }; })
      .sort(function (a, b) { return b.v - a.v; });
    var reasonHtml = reasonList.length
      ? bars(reasonList, 'v')
      : '<div class="empty">没有失败记录</div>';

    var detailRows = rows.map(function (r) {
      var cls = r.action === '成功' ? 'ok' : (r.action === '失败' ? 'bad' : 'warn');
      return '<tr data-f="' + r.flow + '"><td>' + esc(r.title) + '</td><td class="mono">' + esc(r.customerId) +
        '</td><td>' + esc(r.name) + '</td><td>' + esc(r.labels) + '</td>' +
        '<td><span class="tag ' + cls + '">' + esc(r.action) + '</span></td>' +
        '<td>' + esc(r.detail) + '</td><td class="err">' + esc(r.err) + '</td></tr>';
    }).join('');

    var emptyRow = '<tr><td colspan="7" class="empty">没有任何记录</td></tr>';

    return '<!DOCTYPE html>\n<html lang="zh-CN">\n<head>\n<meta charset="utf-8">\n' +
      '<meta name="viewport" content="width=device-width,initial-scale=1">\n' +
      '<title>客源捞回与推公解除 · 结果看板 ' + esc(stampText(now)) + '</title>\n' +
      '<style>' + BOARD_CSS + '</style>\n</head>\n<body>\n' +
      '<header><div class="hd"><h1>客源捞回与推公解除 · 结果看板<span class="board-meta">' + esc(metaLine()) + '</span></h1>' +
      '<div class="meta">生成时间 ' + esc(stampText(now)) + '　·　' +
      '<span class="pill live">已执行真实操作</span>' +
      '</div></div></header>\n' +
      '<main>\n' +
      '<section class="kpis">' +
      '<div class="kpi"><div class="kv">' + total + '</div><div class="kl">命中客户</div></div>' +
      '<div class="kpi"><div class="kv ok">' + okAll + '</div><div class="kl">成功</div></div>' +
      '<div class="kpi"><div class="kv warn">' + partialAll + '</div><div class="kl">部分成功</div></div>' +
      '<div class="kpi"><div class="kv bad">' + badAll + '</div><div class="kl">失败</div></div>' +
      '<div class="kpi"><div class="kv">' + (total ? Math.round((okAll / total) * 100) : 0) + '%</div><div class="kl">成功率</div></div>' +
      '</section>\n' +
      '<section class="grid">\n' +
      '<div class="card span2"><h2>各流程处理情况</h2><div class="tblwrap"><table class="flow"><thead><tr><th class="l">流程</th><th>命中</th><th>成功</th><th>部分</th><th>失败</th><th>成功率</th></tr></thead><tbody>' +
      (flowRows || '') + '</tbody></table></div></div>\n' +
      '<div class="card"><h2>命中人数</h2>' + bars(flowData, 'total') +
      '<h2 class="mt">失败情况</h2>' + bars(flowData, 'bad') + '</div>\n' +
      '<div class="card"><h2>失败原因分布</h2>' + reasonHtml + '</div>\n' +
      '</section>\n' +
      '<section class="card"><h2>明细 <span class="sub">（共 ' + total + ' 行）</span></h2>' +
      '<div class="filters">' +
      '<button class="f on" data-f="0">全部</button>' +
      '<button class="f" data-f="1">流程一</button>' +
      '<button class="f" data-f="2">流程二</button>' +
      '<button class="f" data-f="3">流程三</button>' +
      '<input id="q" type="search" placeholder="搜客源编号 / 姓名"></div>' +
      '<div class="tblwrap"><table class="detail"><thead><tr><th>流程</th><th>客源编号</th><th>姓名</th><th>标签</th><th>结果</th><th>动作</th><th>失败原因</th></tr></thead>' +
      '<tbody id="rows">' + (detailRows || emptyRow) + '</tbody></table></div></section>\n' +
      '</main>\n<footer>本页为离线单文件，不含任何账号信息；浏览器打开即可查看，可直接转发存档。</footer>\n' +
      '<script>' + BOARD_JS + '</script>\n</body>\n</html>';
  }

  var BOARD_CSS = [
    '*{box-sizing:border-box}',
    'body{margin:0;background:#f5f6f7;color:#1f2329;font:14px/1.6 -apple-system,BlinkMacSystemFont,"PingFang SC","Microsoft YaHei",sans-serif}',
    'header{background:#fff;border-bottom:1px solid #e5e6eb;padding:18px 24px}',
    '.hd{max-width:1180px;margin:0 auto;display:flex;flex-wrap:wrap;gap:8px;justify-content:space-between;align-items:flex-end}',
    'h1{margin:0;font-size:20px;font-weight:600}',
    '.board-meta{margin-left:10px;font-size:12px;font-weight:400;color:#646a73}',
    '.meta{color:#646a73;font-size:13px}',
    '.pill{display:inline-block;padding:2px 10px;border-radius:10px;font-size:12px}',
    '.pill.dry{background:#fff7e8;color:#d25f00}.pill.live{background:#fde2e2;color:#c4302b}',
    'main{max-width:1180px;margin:0 auto;padding:20px 24px 40px}',
    '.kpis{display:grid;grid-template-columns:repeat(5,1fr);gap:14px;margin-bottom:18px}',
    '.kpi{background:#fff;border:1px solid #e5e6eb;border-radius:10px;padding:14px 16px}',
    '.kv{font-size:28px;font-weight:600;line-height:1.2}.kv.ok{color:#2ea121}.kv.warn{color:#d25f00}.kv.bad{color:#c4302b}',
    '.kl{color:#646a73;font-size:13px;margin-top:2px}',
    '.grid{display:grid;grid-template-columns:minmax(0,1fr) minmax(0,1fr);gap:14px;margin-bottom:18px}',
    '.grid>*{min-width:0}',
    'main,.card{min-width:0}',
    '.grid .span2{grid-column:1 / -1}',
    '.card{background:#fff;border:1px solid #e5e6eb;border-radius:10px;padding:16px 18px}',
    'h2{margin:0 0 12px;font-size:15px;font-weight:600}h2.mt{margin-top:18px}',
    '.sub{color:#8a94a6;font-size:12px;font-weight:400}',
    'table{width:100%;border-collapse:collapse;font-size:13px}',
    'th,td{padding:8px 10px;text-align:center;border-bottom:1px solid #f0f1f3;white-space:nowrap}',
    'td.l{white-space:normal;min-width:260px}',
    'table.flow td.l .sub{white-space:normal}',
    'th{color:#646a73;font-weight:500;background:#fafbfc;white-space:nowrap}',
    'td.l,th.l{text-align:left}td.ok,.ok{color:#2ea121}td.bad,.bad{color:#c4302b}td.warn,.warn{color:#d25f00}',
    '.mono{font-family:ui-monospace,Menlo,Consolas,monospace;font-size:12px}',
    '.bar{display:flex;align-items:center;gap:8px;margin:6px 0}',
    '.bl{width:96px;flex:none;color:#4e5969;font-size:12px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}',
    '.bt{flex:1;height:10px;background:#f2f3f5;border-radius:5px;overflow:hidden}',
    '.bt i{display:block;height:100%;background:#3370ff;border-radius:5px}',
    '.bv{width:36px;text-align:right;font-size:12px;color:#4e5969;font-variant-numeric:tabular-nums}',
    '.mini{display:inline-block;width:64px;height:6px;background:#f2f3f5;border-radius:3px;overflow:hidden;vertical-align:middle;margin-right:6px}',
    '.mini i{display:block;height:100%;background:#2ea121}',
    '.tag{display:inline-block;padding:1px 8px;border-radius:9px;font-size:12px;white-space:nowrap}',
    '.tag.ok{background:#e8f7e6;color:#2ea121}.tag.warn{background:#fff3e0;color:#d25f00}.tag.bad{background:#fde8e8;color:#c4302b}',
    '.err{color:#c4302b;font-size:12px;text-align:left}',
    '.empty{color:#8a94a6;text-align:center;padding:18px 0;font-size:13px}',
    '.filters{display:flex;gap:8px;flex-wrap:wrap;margin-bottom:10px}',
    '.filters .f{border:1px solid #d0d5dc;background:#fff;border-radius:6px;padding:5px 12px;cursor:pointer;font-size:13px;color:#1f2329}',
    '.filters .f.on{background:#3370ff;border-color:#3370ff;color:#fff}',
    '#q{flex:1;min-width:160px;border:1px solid #d0d5dc;border-radius:6px;padding:5px 10px;font-size:13px}',
    '.tblwrap{overflow:auto;max-height:60vh}',
    'table.detail thead th{position:sticky;top:0;z-index:1}',
    'table.detail td{text-align:left;vertical-align:top}',
    'footer{color:#8a94a6;font-size:12px;text-align:center;padding:0 24px 30px}',
    '@media (max-width:900px){.kpis{grid-template-columns:repeat(2,1fr)}.grid{grid-template-columns:1fr}.grid .span2{grid-column:auto}.hd{flex-direction:column;align-items:flex-start}main{padding:14px}table.flow{display:block;width:100%}table.flow thead,table.flow tbody{display:table;width:560px}table.flow td.l{min-width:200px}.tblwrap{overflow-x:auto}table.detail{min-width:680px}}'
  ].join('\n');

  var BOARD_JS = [
    '(function(){',
    'var bs=[].slice.call(document.querySelectorAll(".filters .f"));',
    'var rows=[].slice.call(document.querySelectorAll("#rows tr[data-f]"));',
    'var q=document.getElementById("q");var cur=0;',
    'function apply(){var kw=(q.value||"").toLowerCase();var n=0;',
    'rows.forEach(function(r){var okF=!cur||r.getAttribute("data-f")===String(cur);',
    'var okK=!kw||r.textContent.toLowerCase().indexOf(kw)>=0;',
    'var show=okF&&okK;r.style.display=show?"":"none";if(show)n++;});',
    'var e=document.getElementById("nores");',
    'if(!n&&!document.getElementById("nores")&&rows.length){var tr=document.createElement("tr");tr.id="nores";',
    'tr.innerHTML=\'<td colspan="7" class="empty">没有符合条件的记录</td>\';document.getElementById("rows").appendChild(tr);}',
    'else if(n&&e){e.parentNode.removeChild(e);}}',
    'bs.forEach(function(b){b.onclick=function(){bs.forEach(function(x){x.className="f"});b.className="f on";cur=Number(b.getAttribute("data-f"));apply();};});',
    'q.oninput=apply;})();'
  ].join('\n');

  function onExport() {
    if (!state.results.length) { log('还没有结果，先扫描并执行一次再导出。'); return; }
    var html = buildHtml(normRows());
    var d = new Date();
    var fname = '捞客看板_' + d.getFullYear() + pad(d.getMonth() + 1) + pad(d.getDate()) + '_' +
      pad(d.getHours()) + pad(d.getMinutes()) + '.html';
    var blob = new Blob(['﻿' + html], { type: 'text/html;charset=utf-8' });
    var a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = fname;
    document.body.appendChild(a);
    a.click();
    setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 2000);
    log('已导出看板：' + fname + '（双击即可打开）');
  }
  // ---------- 启动 ----------

  function boot() {
    if (!document.body) { setTimeout(boot, 300); return; }
    buildPanel();
    renderStatus();
    log('已就绪。点「开始扫描」先看命中的客户，确认无误后点「执行」。');
    if (!window._CURRENT_USER_ || !window._CURRENT_USER_.userId) {
      log('提示：未读到登录人信息，可能未登录或页面还未加载完，请刷新页面后再试。');
    }
  }

  boot();
})();