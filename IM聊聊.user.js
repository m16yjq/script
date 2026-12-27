// ==UserScript==
// @name        IM聊聊
// @namespace    https://house.link.lianjia.com/
// @version      2.4.4
// @description  在维护人名字后加【去IM聊聊】按钮，点击直接打开 IM 聊天窗口并填入维护人工号；IM 窗口内浮窗展示精简房源文案，可一键带入聊天输入框或放弃。
// @author       有你真好
// @match        https://house.link.lianjia.com/housedel/view*
// @match        https://im.ke.com/
// @grant        GM_setValue
// @grant        GM_getValue
// @grant        GM_addStyle
// @grant        GM_registerMenuCommand
// @run-at       document-idle
// @updateURL    https://cdn.jsdelivr.net/gh/m16yjq/script@main/IM聊聊.user.js
// @downloadURL  https://cdn.jsdelivr.net/gh/m16yjq/script@main/IM聊聊.user.js
// ==/UserScript==

(function () {
  'use strict';

  /* ---- 统一元信息与内置 MD 使用说明 ---- */
  var SCRIPT_VERSION = '2.4.4';
  var SCRIPT_AUTHOR = '有你真好';
  var SCRIPT_UPDATED = '2026年12月27日 17:31';
  function metaLine() {
    return 'v' + SCRIPT_VERSION + ' · 作者：' + SCRIPT_AUTHOR + ' · 更新于 ' + SCRIPT_UPDATED;
  }
  var USAGE_ICON = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAABYAAAAWCAYAAADEtGw7AAADNElEQVR4AbSUSWiTURDHZ977TE2qdavUtrQFixUlFUQRrQjSiwcFQW+KoBdFQfTgviGo4AKCigsuF/WmHvTghiAetLfWirVim2pLVLrbxjRN8t6M81nSNP1SAoIf8zLzZv7v97285VPwn56JwFgEkF/mOKuqtb6/UelvJ5SOX0RFx5QeXqucL/Md51QJQLnMKysjWxJLAUrL/P5zm0A9v0+0+RrZit1kfVuYcA/ZvFtk510mPrpAOc+qHGelwH3SMswDDgDMKQsELh2fU7xzz/SCQCkzaBmCY5oPGJaQxRtMC5cSPyh2nOVSzjAPWESbthcWrl+2qFpNGhjIEI/vzGCCA8xFFcx7x9c84PmIW2uDQa1fvQJMJsfrPf0SgQcZascXPOAqxCpfSwtgNDqqNRL1AkKXtITEY81dohnAU8bm3NgDZkvgtLW5tb/Nym8YMXFS6eb9SjdKHCfJpcyNfwL2p/op7wHXAzT0kOyYKNxBPYB0E3WoTsGudsQrLaAywM2ouR7hscgzzAMOIezbi6rpjtJD91DHTisdeqrxOhPULmY6FATKdwe5L/2sFJ8AbghbezaDKh1XIy5tP4x5V0dm9UWyNWfZ1jwntaGYYNkV4INniCpLmDWL/LXSZgfik49M6wcBQpLKMA9YqhQB6O0CaOwGeF+eh4kVs2bWBCsrfX4ERBF0oOILCI9kptv6AMKSct8lLm3ZwOkqgJJnVtG0goKAIHFk6aER0WoLd+WUyxzGytNxLjCi1v7JxBpjsdFRjkSo5fqJn8hygTkej0f6u3uGY3IL3aOXFJKcZWsRPX9fSqOWC0zDyWT7y2j05YPo0K8XqOwTpSMPERuixrQKxT0c4ryWCwyy3f1h5Jt3gRtvI8avIn5oQjjyaWTT/h0sc8krys9fd6SifPEFhXlHiRbJd3jtbAB3qaWc3VT2dDorH4FAqd9fvYC5YC6RXsI8da6lNYUAU9Mqb5QTLAITiUR6Yp2dDETwGwH6FHbIpZA99AJTGRmXCrN7AQyG4/HbpxKJpqtKm8NaN31FPP8dQErZx7jZnGARmZAxb58aU32S7KRnxgRbjXkjeffkictufwAAAP//GGaOAgAAAAZJREFUAwDIQTM8r8dTxwAAAABJRU5ErkJggg==';
  var USAGE_MD = [
    '# IM聊聊 · 使用说明',
    '%META%',
    '',
    '## 功能一览',
    '- **维护人一键开聊**：房源详情页在维护人姓名后自动加「去IM聊聊」按钮，点击打开 IM 聊天窗口并自动填入对方工号。',
    '- **房源文案浮窗**：进入 IM 窗口后右下角弹出「房源信息」浮窗，自动生成精简房源介绍，可直接修改。',
    '- **一键带入**：点「一键带入」把文案写入聊天输入框；点「放弃」关闭浮窗。',
    '- **浮窗可拖动**：按住「房源信息」标题栏即可移动位置。',
    '',
    '## 快速开始',
    '1. 打开链家 LINK 房源详情页，等待维护人区域出现「去IM聊聊」。',
    '2. 点击后 IM 窗口打开，房源信息浮窗自动出现。',
    '3. 核对文案后点「一键带入」，再按平时方式发送。',
    '',
    '## 菜单与排查',
    '- 脚本猫菜单提供「重新扫描维护人按钮」「预览房源卡片参数」。',
    '- 若按钮未出现，点「重新扫描维护人按钮」；若浮窗未出现，刷新 IM 窗口后重试。'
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
      '#im-usage-box{position:fixed;right:24px;bottom:24px;z-index:2147483647;width:min(460px,calc(100vw - 32px));max-height:76vh;overflow:auto;',
      ' background:#fff;color:#1f2937;border:1px solid #e2e8f0;border-radius:12px;box-shadow:0 18px 48px rgba(15,23,42,.22);',
      ' font:13px/1.65 -apple-system,"Microsoft YaHei",sans-serif;display:none}',
      '#im-usage-box .u-hd{position:sticky;top:0;display:flex;align-items:center;justify-content:space-between;',
      ' padding:10px 16px;background:#f8fafc;border-bottom:1px solid #e2e8f0}',
      '#im-usage-box .u-hd b{font-size:14px;color:#14263f}',
      '#im-usage-box .u-close{border:1px solid #e2e8f0;background:#fff;color:#475569;border-radius:6px;padding:3px 10px;font:inherit;font-size:12px;cursor:pointer}',
      '#im-usage-box .u-bd{padding:14px 16px}',
      '#im-usage-box h1{font-size:16px;margin:0 0 4px;color:#14263f}',
      '#im-usage-box h2{font-size:13px;margin:14px 0 6px;color:#1d4ed8;border-bottom:1px dashed #dbe3ec;padding-bottom:4px}',
      '#im-usage-box p{margin:6px 0;font-size:12px;color:#475569}',
      '#im-usage-box .u-li{margin:4px 0;font-size:12.5px;color:#334155}',
      '#im-usage-box code{background:#f1f5f9;color:#1d4ed8;padding:1px 5px;border-radius:4px;font:12px Consolas,monospace}',
      '#im-usage-box b{color:#14263f}',
      '.im-meta{font-size:10.5px;font-weight:400;color:#64748b;margin-left:8px;white-space:nowrap}',
      '#im-card-panel .im-usage-btn{box-sizing:border-box;display:inline-flex;align-items:center;justify-content:center;',
      ' width:22px!important;height:22px!important;min-width:22px!important;max-width:22px!important;min-height:22px!important;max-height:22px!important;',
      ' padding:0;border:0;border-radius:50%;background:transparent;background-size:20px 20px;background-repeat:no-repeat;background-position:center;',
      ' margin-left:auto;margin-right:8px;font-size:0!important;line-height:0;color:transparent;cursor:pointer;flex:none;transition:opacity .15s}',
      '#im-card-panel .im-usage-btn:hover,#im-card-panel .im-usage-btn:focus-visible{opacity:.82;outline:none}'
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
      uBox.id = 'im-usage-box';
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

  var TAG = '[IM聊聊]';
  var KEY_CHAT_ID = 'im_chat_live_id';  // 聊天窗口要定位的同事工号
  var KEY_CHAT_TS = 'im_chat_live_ts';
  var KEY_CARD = 'im_chat_card';        // IM 窗口浮窗要展示的房源信息
  var KEY_CARD_TS = 'im_chat_card_ts';

  function log() {
    var args = Array.prototype.slice.call(arguments);
    console.log.apply(console, [TAG].concat(args));
  }

  /* ---------- 公共：打开 IM 窗口（右半屏、约一半宽，固定名可复用） ---------- */
  var imWin = null;
  function openImWindow(url, fixedName) {
    var sw = screen.availWidth || 1440;
    var sh = screen.availHeight || 900;
    var w = Math.round(sw / 2);
    var h = sh;
    var x = Math.round(sw / 2);
    var y = 0;
    var feats = 'width=' + w + ',height=' + h + ',left=' + x + ',top=' + y +
      ',resizable=yes,scrollbars=yes,location=yes,toolbar=no,menubar=no,status=no';
    var name = fixedName || ('im_chat_' + Date.now());
    if (!fixedName) {
      // 未指定固定窗口名时，每次开新窗口并关掉上一个
      try { if (imWin && !imWin.closed) imWin.close(); } catch (e) {}
    }
    imWin = window.open(url, name, feats);
    if (!imWin) alert('弹窗被浏览器拦截，请允许本网站弹出窗口后重试。');
  }

  function visible(el) {
    var r = el.getBoundingClientRect();
    return r.width > 0 && r.height > 0;
  }

  function fill(input, value) {
    var proto = input.tagName === 'TEXTAREA' ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype;
    var setter = Object.getOwnPropertyDescriptor(proto, 'value').set;
    setter.call(input, value);
    input.dispatchEvent(new Event('input', { bubbles: true }));
    input.dispatchEvent(new Event('change', { bubbles: true }));
    input.focus();
  }

  /* ==========================================================
   * IM 页：聊天模式
   *  - 工号填到主页搜索框，用户点头像进聊天
   *  - 弹出房源信息浮窗（一键带入 / 放弃）
   * ========================================================== */
  if (location.hostname === 'im.ke.com') {
    // 只在 IM 主窗口（https://im.ke.com/）运行，避免误入 /transmitHousingData 等转发房源页
    if (location.pathname !== '/' && location.pathname !== '/index.html') return;
    runImSide();
    return;
  }

  /* ==========================================================
   * 房源详情页
   * ========================================================== */
  if (location.hostname.indexOf('lianjia.com') === -1) return;
  runHouseSide();

  function runHouseSide() {
    GM_addStyle([
      '.im-chat-btn{display:inline-block;margin-left:6px;padding:2px 8px;font-size:12px;line-height:18px;',
      'color:#fff;background:#00ae66;border:0;border-radius:3px;cursor:pointer;vertical-align:middle;white-space:nowrap}',
      '.im-chat-btn:hover{background:#009957}',
      '#im-diag{position:fixed;right:10px;top:10px;z-index:2147483647;max-width:460px;',
      'background:#fffbe6;border:2px solid #f5a623;padding:10px 12px;font:12px/1.6 monospace;',
      'color:#333;box-shadow:0 2px 12px rgba(0,0,0,.3);white-space:pre-wrap;word-break:break-all}',
      '#im-diag .im-diag-x{position:absolute;right:8px;top:5px;cursor:pointer;font-size:18px;color:#999;line-height:1;padding:0 3px}',
      '#im-diag .im-diag-x:hover{color:#000}'
    ].join(''));

    if (typeof GM_registerMenuCommand === 'function') {
      GM_registerMenuCommand('重新扫描维护人按钮', function () { scan(); });
      GM_registerMenuCommand('预览房源卡片参数', function () {
        var d = buildCardData();
        var h1 = document.querySelector(NAME_SEL);
        var pEl = document.querySelector(PRICE_SEL);
        var rawName = h1 ? (h1.innerText || h1.textContent || '') : '(h1未命中)';
        var rawPrice = pEl ? (pEl.innerText || pEl.textContent || '') : '(price-wrap未命中)';
        alert(JSON.stringify(d, null, 2) +
          '\n\n---楼盘名 h1 文字---\n' + rawName +
          '\n\n---价格 price-wrap 文字---\n' + rawPrice);
      });
    }

    cleanupAll();

    var diag = null;
    var failCount = 0;      // 连续找不到按钮的次数
    var diagDismissed = false; // 用户是否手动关过错误窗口（本次页面不再自动弹）
    scan();
    var timer = setInterval(scan, 2000);
    window.addEventListener('beforeunload', function () { clearInterval(timer); });

    function cleanupAll() {
      var btns = document.querySelectorAll('.im-chat-btn');
      for (var i = 0; i < btns.length; i++) btns[i].remove();
      var marked = document.querySelectorAll('[data-im-done]');
      for (var j = 0; j < marked.length; j++) marked[j].removeAttribute('data-im-done');
    }

    /* ---------- 房源卡片数据 ---------- */
    var TITLE_SEL = '#root > div > div > div > div > div.detail-basic-title';
    var INFO_SEL = '#root > div > div > div > div > div.left-container > div.detail-basic-info';
    // 用户从开发者工具复制的精确选择器：楼盘名在标题区 h1，价格在价格区 price-wrap。
    // 直接读这两个元素自身文字，最可靠，作为第一优先。
    var NAME_SEL = TITLE_SEL + ' > h1';
    var PRICE_SEL = INFO_SEL + ' > div > div.price-view.flex-item.flex-row > div.price-wrap.flex-column';

    function txt(sel) {
      var el = document.querySelector(sel);
      return el ? (el.innerText || el.textContent || '') : '';
    }
    function pick(text, label) {
      var re = new RegExp(label + '[^\\u4e00-\\u9fa5A-Za-z0-9]{0,6}([\\u4e00-\\u9fa5A-Za-z0-9][^\\s，,;；]*)');
      var m = text.match(re);
      return m ? m[1] : '';
    }
    // 递归在对象里找含某些 key 的值（用于读 window.__INITIAL_STATE__）
    function deepFind(obj, keys, depth) {
      if (!obj || typeof obj !== 'object' || depth > 8) return null;
      for (var i = 0; i < keys.length; i++) {
        if (obj[keys[i]] !== undefined && obj[keys[i]] !== null && obj[keys[i]] !== '') return obj[keys[i]];
      }
      var ks = Object.keys(obj);
      for (var k = 0; k < ks.length; k++) {
        var r = deepFind(obj[ks[k]], keys, depth + 1);
        if (r !== null) return r;
      }
      return null;
    }

    // 在对象里递归找「价格」字段（排除单价/均价等干扰 key）
    function findPrice(obj, depth) {
      if (!obj || typeof obj !== 'object' || depth > 8) return 0;
      var ks = Object.keys(obj);
      for (var i = 0; i < ks.length; i++) {
        var k = ks[i].toLowerCase();
        // 跳过单价/均价/装修装饰等干扰字段（「装修预计13万」曾把价格读成13万）
        if (/unit|avg|average|single|square|priceper|参考|均价|单价|decorat|fitment|renovat|预计|装修|装饰|design/.test(k)) continue;
        if (/price|总价|售价|挂牌价/.test(k)) {
          var v = obj[ks[i]];
          if (typeof v === 'number' && v > 10000 && v < 1e9) {
            // 链家卡片价格单位是元；若读到的值偏小(疑似万元)则换算
            return v < 100000 ? Math.round(v * 10000) : Math.round(v);
          }
          if (typeof v === 'string') {
            var m = v.replace(/,/g, '').match(/(\d+(?:\.\d+)?)/);
            if (m) {
              var n = parseFloat(m[1]);
              return n < 100000 ? Math.round(n * 10000) : Math.round(n);
            }
          }
        }
      }
      for (var j = 0; j < ks.length; j++) {
        var r = findPrice(obj[ks[j]], depth + 1);
        if (r) return r;
      }
      return 0;
    }

    function buildCardData() {
      var title = txt(TITLE_SEL);
      var info = txt(INFO_SEL);
      var code = (title.match(/房源编号\s*[:：]?\s*(\d{8,15})/) || [])[1] ||
                 (location.search.match(/housedelCode=(\d+)/) || [])[1] || '';

      // 标题、图片：优先从页面全局数据取（登录态下完整）
      var st = null;
      try { st = window.__INITIAL_STATE__; } catch (e) {}
      // 楼盘名（用户要求：只取 detail-basic-title 里的楼盘名，不带「钥匙/VR房/满五」等标签）。
      // 链家标题区的楼盘名是 href 含 toRedirectHdicDistrict 的链接，最可靠。
      var houseName = '';
      // 第一优先：标题区 h1 自身文字（用户提供的精确选择器）
      var h1 = document.querySelector(NAME_SEL);
      if (h1) houseName = (h1.innerText || h1.textContent || '').trim();
      // 兜底：标题区的楼盘名链接
      if (!houseName) {
        var titleEl = document.querySelector(TITLE_SEL);
        if (titleEl) {
          var nameLink = titleEl.querySelector('a[href*="toRedirectHdicDistrict"]');
          if (nameLink) houseName = (nameLink.textContent || '').trim();
          if (!houseName) {
            var as = titleEl.querySelectorAll('a');
            for (var k = 0; k < as.length; k++) {
              var at = (as[k].textContent || '').trim();
              if (at && !/分享此房源|房源编号|^\d/.test(at)) { houseName = at; break; }
            }
          }
        }
      }
      // 保留 h1 完整文字（含括号后缀，如「中凯城市之光(静安)」），这是楼盘名的一部分，不去掉。
      // 兜底：全局数据里的明确楼盘字段（不用通用 title/name，避免误抓「分享此房源」）
      if (!houseName && st) {
        houseName = deepFind(st, ['communityName', 'buildingName', 'xiaoquName', 'resblockName', 'houseName', 'houseTitle'], 0);
        if (typeof houseName !== 'string') houseName = '';
      }
      var houseImg = deepFind(st, ['houseImgUrl', 'imgUrl', 'mainImgUrl', 'coverUrl', 'imageUrl'], 0) || '';
      // 兜底：主图 img（取可见的 ljcdn 大图）
      if (!houseImg) {
        var imgs = document.querySelectorAll('img');
        for (var j = 0; j < imgs.length; j++) {
          var src = imgs[j].src || imgs[j].getAttribute('data-src') || '';
          if (src.indexOf('ljcdn.com') !== -1 && imgs[j].getBoundingClientRect().width > 100) {
            houseImg = src; break;
          }
        }
      }

      // 户型：形如「3-1-1-1」= 3室1厅1厨1卫。第1段=室，第2段=厅。
      // 用专门的正则抓「户型」后紧跟的 数字-数字-数字-数字，避免 pick 正则漏抓首段。
      var lm = info.match(/户型[^\d]{0,12}(\d)\s*[-－—]\s*(\d)\s*[-－—]?\s*(\d)?\s*[-－—]?\s*(\d)?/);
      var bedroom = lm ? parseInt(lm[1], 10) : 0; // 室（第1段）
      var hall = lm ? parseInt(lm[2], 10) : 0;    // 厅（第2段）
      var area = (info.match(/面积[^\u4e00-\u9fa5A-Za-z0-9]{0,6}([\d.]+)/) || [])[1] || '';
      var orientation = pick(info, '朝向').replace(/[\/／]/g, ' ').replace(/\s+/g, ' ').trim();

      // 价格：第一优先用价格区 price-wrap 自身文字（用户提供的精确选择器）。
      // 价格区里「万」常是独立节点，故先匹配「数字+万」，再取第一个数字（总价排最前）。
      function priceFromText(t) {
        t = t || '';
        var pm = t.match(/(\d+(?:\.\d+)?)\s*万/);
        if (pm) return Math.round(parseFloat(pm[1]) * 10000);
        var hm = t.match(/(\d{2,6})/);
        return hm ? Math.round(parseFloat(hm[1]) * 10000) : 0;
      }
      var price = 0;
      var priceEl = document.querySelector(PRICE_SEL);
      if (priceEl) price = priceFromText(priceEl.innerText || priceEl.textContent || '');
      // 兜底1：从信息区「户型」之前的总价区取
      if (!price) price = priceFromText(info.split(/户型/)[0]);
      // 兜底2：全局数据（已排除装修/单价等干扰字段）
      if (!price) { try { price = findPrice(st, 0); } catch (e) {} }
      log('价格提取:', price, '| 价格区文字:', priceEl ? (priceEl.innerText || '').slice(0, 60) : '(选择器未命中)');

      return {
        houseCode: code,
        houseType: 1,
        houseState: 1,
        houseName: houseName,
        houseImgUrl: houseImg,
        houseHallCount: hall,       // 厅数（户型第2段）
        houseBedroomCount: bedroom, // 室数（户型第1段）
        area: area ? parseFloat(area) : 0,
        price: price,
        orientation: orientation,
        schemeUrl: code ? ('https://m.ke.com/sh/ershoufang/' + code + '.html') : ''
      };
    }

    /* ---------- 定位维护人名字链接 ---------- */
    var EXACT = '#root > div > div > div > div > div.left-container > div.detail-basic-info > div > ' +
      'div.price-view.flex-item.flex-row > div.house-wrap.seperate.flex-column.flex-item > ' +
      'div:nth-child(5) > span:nth-child(2) > span.holderInfoName > span > div > a';
    function findMaintainerLink() {
      var selectors = [EXACT, 'span.holderInfoName a', 'span.holderInfoName'];
      var nameRe = /^[\u4e00-\u9fa5]{2,6}(\s*[（(][^）)]{1,10}[）)])?$/;
      for (var s = 0; s < selectors.length; s++) {
        var list = document.querySelectorAll(selectors[s]);
        for (var i = 0; i < list.length; i++) {
          var el = list[i];
          var t = (el.textContent || '').trim();
          if (el.tagName !== 'A') {
            var inner = el.querySelector('a');
            if (inner) { t = (inner.textContent || '').trim(); el = inner; }
          }
          if (nameRe.test(t)) return el;
        }
      }
      var walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT, null, false);
      var node, label = null;
      while ((node = walker.nextNode())) {
        var nt = (node.textContent || '').trim();
        if (nt.indexOf('维护人') !== -1 && nt.length <= 8) { label = node.parentElement; break; }
      }
      if (label) {
        var scope = label;
        for (var lv = 0; lv <= 3 && scope; lv++) {
          var as = scope.querySelectorAll('a');
          for (var k = 0; k < as.length; k++) {
            var at = (as[k].textContent || '').trim();
            if (nameRe.test(at) && !/^(职责|电话|分享|链家|维护|房源|小区|门店|客户)$/.test(at)) return as[k];
          }
          scope = scope.parentElement;
        }
      }
      return null;
    }

    function scan() {
      var link = findMaintainerLink();
      if (!link) {
        // 加载初期找不到按钮是正常的，不弹框；连续 5 次（约10秒）都找不到才判定为真出错
        failCount++;
        if (failCount >= 5 && !diagDismissed) showDiag();
        return;
      }
      failCount = 0;
      hideDiag();
      var btns = document.querySelectorAll('.im-chat-btn');
      for (var i = 0; i < btns.length; i++) {
        if (btns[i].previousElementSibling !== link) btns[i].remove();
      }
      var nxt = link.nextElementSibling;
      if (nxt && nxt.classList && nxt.classList.contains('im-chat-btn')) return;
      addButton(link);
    }

    function addButton(link) {
      var btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'im-chat-btn';
      btn.textContent = '去IM聊聊';
      btn.addEventListener('click', function (e) {
        e.preventDefault();
        e.stopPropagation();
        onClick(link);
      });
      link.insertAdjacentElement('afterend', btn);
      log('已加按钮:', link.textContent.trim());
    }

    function onClick(link) {
      var id = (link.getAttribute('data-emp-id') || '').trim();
      if (/^\d{6,10}$/.test(id)) { openChatWith(id); return; }

      log('触发名字点击以获取名片...');
      var prevent = function (e) { if (e.target === link) e.preventDefault(); };
      document.addEventListener('click', prevent, true);
      try { link.click(); } catch (e) { log('click 异常', e); }
      setTimeout(function () {
        document.removeEventListener('click', prevent, true);
      }, 80);

      pollPopup(0, function (found) {
        if (found) {
          link.setAttribute('data-emp-id', found);
          openChatWith(found);
        } else {
          var manual = (prompt('未能自动读取工号。请先点开同事名片查看“系统号”，再输入：', '') || '').trim();
          if (/^\d{6,10}$/.test(manual)) {
            link.setAttribute('data-emp-id', manual);
            openChatWith(manual);
          }
        }
      });
    }

    function pollPopup(n, cb) {
      var nodes = document.querySelectorAll('div,span,p,li,td,section');
      for (var i = 0; i < nodes.length; i++) {
        var t = (nodes[i].textContent || '').trim();
        if (t.length > 300) continue;
        var m = t.match(/系统号\s*[:：]\s*(\d{6,8})/);
        if (m) { cb(m[1]); return; }
      }
      if (n > 40) { cb(null); return; }
      setTimeout(function () { pollPopup(n + 1, cb); }, 150);
    }

    // 直接打开 IM 聊天窗口：填入维护人工号，并把房源信息带过去（IM 窗口里的浮窗展示）
    function openChatWith(empId) {
      var card = buildCardData();
      GM_setValue(KEY_CARD, JSON.stringify(card));
      GM_setValue(KEY_CARD_TS, Date.now());
      GM_setValue(KEY_CHAT_ID, empId);
      GM_setValue(KEY_CHAT_TS, Date.now());
      log('打开 IM 聊天窗口, 工号:', empId);
      openImWindow('https://im.ke.com/', 'im_chat_live');
    }

    function showDiag() {
      var lines = [];
      var sels = ['精确路径', 'span.holderInfoName a', 'span.holderInfoName'];
      var selFns = [
        function () { return document.querySelectorAll(EXACT); },
        function () { return document.querySelectorAll('span.holderInfoName a'); },
        function () { return document.querySelectorAll('span.holderInfoName'); }
      ];
      for (var s = 0; s < sels.length; s++) {
        var list = selFns[s]();
        lines.push(sels[s] + ' → ' + list.length);
        for (var i = 0; i < Math.min(list.length, 5); i++) {
          lines.push('  [' + (list[i].textContent || '').trim().slice(0, 12) + ']');
        }
      }
      if (!diag) {
        diag = document.createElement('div');
        diag.id = 'im-diag';
        diag.innerHTML = '<span class="im-diag-x" title="关闭">×</span>' +
          '<div class="im-diag-body"></div>';
        document.body.appendChild(diag);
        diag.querySelector('.im-diag-x').addEventListener('click', function () {
          diagDismissed = true;   // 用户关掉后本次不再自动弹
          hideDiag();
        });
      }
      diag.querySelector('.im-diag-body').textContent =
        '【IM脚本出错 - 没找到维护人按钮，请截图反馈】\n' + lines.join('\n');
    }
    function hideDiag() {
      if (diag) { diag.remove(); diag = null; }
    }
  }

  /* ----------------------------------------------------------
   * IM 页逻辑：定位同事 + 房源信息浮窗
   * -------------------------------------------------------- */
  function runImSide() {
    GM_addStyle([
      '#im-card-panel{position:fixed;right:16px;bottom:16px;z-index:2147483600;width:300px;max-width:calc(100vw - 32px);',
      'background:#fff;border:1px solid #e3e6ea;border-radius:10px;box-shadow:0 8px 28px rgba(0,0,0,.18);',
      'font:13px/1.6 -apple-system,"Microsoft YaHei",sans-serif;color:#333;overflow:hidden}',
      '#im-card-panel .im-card-head{display:flex;justify-content:space-between;align-items:center;padding:8px 12px;',
      'background:#f5f7fa;border-bottom:1px solid #e8eaee;font-weight:600;cursor:move;user-select:none}',
      '#im-card-panel .im-card-x{cursor:pointer;font-size:18px;line-height:1;color:#999;padding:0 2px}',
      '#im-card-panel .im-card-x:hover{color:#000}',
      '#im-card-panel .im-card-text{display:block;box-sizing:border-box;width:calc(100% - 24px);margin:8px 12px 0;',
      'padding:8px;height:120px;border:1px solid #dcdfe6;border-radius:6px;resize:vertical;outline:none;',
      'font:12px/1.6 -apple-system,"Microsoft YaHei",sans-serif;color:#333}',
      '#im-card-panel .im-card-text:focus{border-color:#00ae66}',
      '#im-card-panel .im-card-foot{display:flex;gap:8px;padding:10px 12px 12px}',
      '#im-card-panel .im-card-foot button{flex:1;padding:7px 0;border:0;border-radius:5px;cursor:pointer;font-size:13px}',
      '#im-card-panel .im-card-ok{background:#00ae66;color:#fff}',
      '#im-card-panel .im-card-ok:hover{background:#009957}',
      '#im-card-panel .im-card-no{background:#f0f0f0;color:#555}',
      '#im-card-panel .im-card-tip{padding:0 12px 10px;font-size:12px;color:#888}',
      '#im-card-panel .im-card-tip:empty{padding-bottom:0}',
      '#im-card-panel .im-card-tip.ok{color:#009957}',
      '#im-card-panel .im-card-tip.err{color:#d4380d}'
    ].join(''));

    runChatMode();
  }

  // 聊天窗口：工号填入主页搜索框（用户点头像进会话）；并弹出房源信息浮窗
  function runChatMode() {
    var id = GM_getValue(KEY_CHAT_ID, '');
    var ts = GM_getValue(KEY_CHAT_TS, 0);
    log('聊天窗口启动, id=', id, 'ts=', ts);
    if (id && Date.now() - ts <= 5 * 60 * 1000) {
      waitForChatSearch(function (input) {
        if (!input) { log('未找到聊天页搜索框'); return; }
        fill(input, id);
        GM_setValue(KEY_CHAT_ID, '');
        log('聊天窗口已定位同事工号:', id);
      });
    }
    showCardPanel(id);
  }

  /* ---------- 房源信息浮窗（IM 窗口内） ---------- */
  function readCard() {
    var raw = GM_getValue(KEY_CARD, '');
    var ts = GM_getValue(KEY_CARD_TS, 0);
    if (!raw || Date.now() - ts > 5 * 60 * 1000) return null;
    try { return JSON.parse(raw); } catch (e) { return null; }
  }

  function formatPrice(price) {
    if (!price) return '';
    return (Math.round(price / 100) / 100) + '万'; // 元 → 万
  }

  // 精简文案（样板）：
  // 楼盘名    房源编号：xxx
  // 价格：xxx万    面积：xx㎡
  // 我想和你咨询下这套房：
  // 同一行的两个参数之间固定 4 个空格
  function cardLinkUrl(code) {
    return 'lianjiaim://ershou/housedetail?house_id=' + encodeURIComponent(code);
  }

  // 文案（纯文本）：
  // 楼盘名    房源链接：
  // lianjiaim://ershou/housedetail?house_id=xxx
  // 价格：xxx万    面积：xx㎡
  // 我想和你咨询下这套房：
  function buildCardText(card) {
    var lines = [];
    var url = card.houseCode ? cardLinkUrl(card.houseCode) : '';
    var l1 = [];
    if (card.houseName) l1.push(card.houseName);
    if (url) l1.push('房源链接：');
    if (l1.length) lines.push(l1.join('    '));
    if (url) lines.push(url);
    var l2 = [];
    if (card.price) l2.push('价格：' + formatPrice(card.price));
    if (card.area) l2.push('面积：' + card.area + '㎡');
    if (l2.length) lines.push(l2.join('    '));
    if (lines.length) lines.push('我想和你咨询下这套房：');
    return lines.join('\n');
  }

  function showCardPanel(empId) {
    var card = readCard();
    if (!card) return;
    if (!document.body || document.getElementById('im-card-panel')) return;

    var text = buildCardText(card);
    if (!text) return;

    var panel = document.createElement('div');
    panel.id = 'im-card-panel';
    panel.innerHTML = [
      '<div class="im-card-head"><span>房源信息</span><button type="button" class="im-usage-btn" title="使用说明（悬停查看、点击固定）">?</button><span class="im-meta">' + uEsc(metaLine()) + '</span><span class="im-card-x" title="关闭">×</span></div>',
      '<textarea class="im-card-text" spellcheck="false"></textarea>',
      '<div class="im-card-foot">',
      '<button type="button" class="im-card-ok">一键带入</button>',
      '<button type="button" class="im-card-no">放弃</button>',
      '</div>',
      '<div class="im-card-tip"></div>'
    ].join('');
    document.body.appendChild(panel);
    bindUsageBtn(panel.querySelector('.im-usage-btn'));

    // 浮窗可拖动：按住标题栏移动（× 关闭按钮除外）
    (function makeDraggable() {
      var head = panel.querySelector('.im-card-head');
      var dragging = false;
      var startX = 0, startY = 0, startL = 0, startT = 0;
      head.addEventListener('mousedown', function (e) {
        if (e.target && e.target.closest && e.target.closest('.im-card-x,.im-usage-btn,.im-meta')) return;
        if (e.target && e.target.classList && e.target.classList.contains('im-card-x')) return;
        var r = panel.getBoundingClientRect();
        panel.style.left = r.left + 'px';
        panel.style.top = r.top + 'px';
        panel.style.right = 'auto';
        panel.style.bottom = 'auto';
        dragging = true;
        startX = e.clientX;
        startY = e.clientY;
        startL = r.left;
        startT = r.top;
        e.preventDefault();
      });
      document.addEventListener('mousemove', function (e) {
        if (!dragging || !panel.parentNode) return;
        var maxX = Math.max(0, window.innerWidth - panel.offsetWidth);
        var maxY = Math.max(0, window.innerHeight - panel.offsetHeight);
        var x = Math.max(0, Math.min(startL + (e.clientX - startX), maxX));
        var y = Math.max(0, Math.min(startT + (e.clientY - startY), maxY));
        panel.style.left = x + 'px';
        panel.style.top = y + 'px';
      });
      document.addEventListener('mouseup', function () { dragging = false; });
    })();

    // 默认位置：同事名字（搜索结果里的联系人）下面 50px；找不到就用右下角
    (function defaultPosition() {
      var n = 0;
      (function tick() {
        if (!panel.parentNode) return;               // 浮窗已被关闭
        var el = findContactEl(empId);
        if (el) {
          var r = el.getBoundingClientRect();
          var x = Math.min(Math.max(0, r.left), Math.max(0, window.innerWidth - panel.offsetWidth));
          var y = Math.max(0, Math.min(r.bottom + 50, Math.max(0, window.innerHeight - panel.offsetHeight)));
          panel.style.left = x + 'px';
          panel.style.top = y + 'px';
          panel.style.right = 'auto';
          panel.style.bottom = 'auto';
          return;
        }
        if (n++ < 50) setTimeout(tick, 200);         // 最多等 10 秒
      })();
    })();

    var ta = panel.querySelector('.im-card-text');
    var tip = panel.querySelector('.im-card-tip');
    ta.value = text;

    function setTip(msg, cls) {
      tip.textContent = msg || '';
      tip.className = 'im-card-tip' + (cls ? ' ' + cls : '');
    }

    function closePanel(clear) {
      if (clear) {
        GM_setValue(KEY_CARD, '');
        GM_setValue(KEY_CARD_TS, 0);
      }
      if (panel.parentNode) panel.parentNode.removeChild(panel);
    }
    panel.querySelector('.im-card-x').addEventListener('click', function () { closePanel(true); });
    panel.querySelector('.im-card-no').addEventListener('click', function () { closePanel(true); });

    var busy = false;
    panel.querySelector('.im-card-ok').addEventListener('click', function () {
      if (busy) return;
      var t = ta.value || '';
      if (!t.trim()) { setTip('内容为空，无法带入', 'err'); return; }
      busy = true;
      setTip('正在查找聊天输入框…', '');
      waitForMessageInput(function (input) {
        busy = false;
        if (!panel.parentNode) return;
        if (!input) {
          setTip('没找到聊天输入框：请先点开同事头像进入会话，再点「一键带入」', 'err');
          return;
        }
        fillMessageInput(input, t);
        GM_setValue(KEY_CARD, '');
        GM_setValue(KEY_CARD_TS, 0);
        setTip('✓ 已带入输入框，请检查后发送', 'ok');
        log('已带入房源信息');
      });
    });
  }

  // 聊天页搜索框：placeholder 就是「搜索」
  function waitForChatSearch(cb) {
    var done = false;
    function finish(inp) { if (done) return; done = true; cb(inp); }
    var n = 0;
    (function tryIt() {
      var inp = findChatSearch();
      if (inp) { finish(inp); return; }
      if (n++ > 250) { finish(null); return; }
      setTimeout(tryIt, 200);
    })();
    observeInput(findChatSearch, finish);
  }

  function findChatSearch() {
    var inputs = document.querySelectorAll('input[type="search"], input');
    for (var i = 0; i < inputs.length; i++) {
      var inp = inputs[i];
      var ph = (inp.placeholder || '').trim();
      if (ph !== '搜索') continue;
      var r = inp.getBoundingClientRect();
      if (r.width > 0 && r.height > 0 && r.bottom > 0 && r.top < window.innerHeight) return inp;
    }
    return null;
  }

  // 把命中元素向上扩到整条联系人行（限高/限字数，避免扩到整个下拉容器）
  function rowOf(el) {
    var best = el;
    var p = el.parentElement;
    while (p && p !== document.body) {
      if (p.closest && p.closest('#im-card-panel')) break;
      var pt = (p.textContent || '').trim();
      var r = p.getBoundingClientRect();
      if (pt.length > 120 || r.height > 110) break;
      if (r.top < 0 || r.bottom > window.innerHeight) break;
      best = p;
      p = p.parentElement;
    }
    return best;
  }

  function inOverlay(el) {
    var p = el;
    for (var i = 0; i < 6 && p && p !== document.body; i++) {
      try {
        var pos = getComputedStyle(p).position;
        if (pos === 'absolute' || pos === 'fixed') return true;
      } catch (e) {}
      p = p.parentElement;
    }
    return false;
  }

  // 在搜索结果里找联系人条目：优先含工号的那条（位置最靠上），
  // 否则取搜索框正下方结果列表的第一条（必须在搜索框这一列，排除左侧导航栏）
  function findContactEl(empId) {
    var searchInp = findChatSearch();
    if (!searchInp) return null;
    var sRect = searchInp.getBoundingClientRect();
    var below = sRect.bottom - 8;

    // 结果条目必须在搜索框下方、视口内、且与搜索框同列
    function isValidRow(r) {
      if (r.top < below || r.top >= window.innerHeight || r.bottom <= 0) return false;
      if (r.right <= sRect.left + 10) return false;      // 在搜索框左侧（如左侧导航栏）
      if (r.left >= sRect.right + 300) return false;     // 离得太远
      return true;
    }

    // 1) 含工号的条目（取位置最靠上的一条）
    if (empId) {
      var hit = null, hitTop = Infinity, hitLen = Infinity;
      var nodes = document.querySelectorAll('li, div, p, span');
      for (var i = 0; i < nodes.length; i++) {
        var el = nodes[i];
        if (el.closest && el.closest('#im-card-panel')) continue;
        if (!visible(el)) continue;
        var t = (el.textContent || '').trim();
        if (!t || t.length > 60) continue;
        if (t.indexOf(empId) === -1) continue;
        var r = el.getBoundingClientRect();
        if (!isValidRow(r)) continue;
        if (r.top < hitTop - 1 || (Math.abs(r.top - hitTop) <= 1 && t.length < hitLen)) {
          hit = el; hitTop = r.top; hitLen = t.length;
        }
      }
      if (hit) return rowOf(hit);
    }

    // 2) 兜底：搜索结果列表第一条（搜索框里有内容、带头像的小条目，且在浮层下拉里）
    if (!searchInp.value || !searchInp.value.trim()) return null;
    var fHit = null, fTop = Infinity;
    var items = document.querySelectorAll('li, div');
    for (var j = 0; j < items.length; j++) {
      var it = items[j];
      if (it.closest && it.closest('#im-card-panel')) continue;
      if (!visible(it)) continue;
      if (!it.querySelector('img, [class*="avatar"], [class*="Avatar"]')) continue;
      var itText = (it.textContent || '').trim();
      if (!itText || itText.length > 40) continue;
      var rr = it.getBoundingClientRect();
      if (!isValidRow(rr) || rr.height > 110) continue;
      if (!inOverlay(it)) continue;
      if (rr.top < fTop) { fTop = rr.top; fHit = it; }
    }
    return fHit ? rowOf(fHit) : null;
  }

  /* ---------- 聊天输入框定位与填入 ---------- */
  function waitForMessageInput(cb) {
    var n = 0;
    (function tick() {
      var el = findMessageInput();
      if (el) { cb(el); return; }
      if (n++ >= 30) { cb(null); return; }
      setTimeout(tick, 200);
    })();
  }

  function allDocs() {
    var docs = [document];
    var frames = document.querySelectorAll('iframe');
    for (var i = 0; i < frames.length; i++) {
      try {
        var d = frames[i].contentDocument;
        if (d) docs.push(d);
      } catch (e) {}
    }
    return docs;
  }

  function findMessageInput() {
    var searchInp = findChatSearch();
    var best = null;
    var bestScore = 0;
    var docs = allDocs();
    for (var d = 0; d < docs.length; d++) {
      var els;
      try { els = docs[d].querySelectorAll('textarea, input, [contenteditable="true"]'); } catch (e) { continue; }
      for (var i = 0; i < els.length; i++) {
        var el = els[i];
        if (el === searchInp || !visible(el)) continue;
        if (el.disabled || el.readOnly) continue;
        var type = (el.getAttribute('type') || '').toLowerCase();
        if (el.tagName === 'INPUT' && type && !/^(text|search)$/.test(type)) continue;
        var attrs = [el.getAttribute('placeholder'), el.getAttribute('aria-label'),
          el.getAttribute('data-placeholder')].join(' ');
        var cls = (typeof el.className === 'string') ? el.className : '';
        var score = 1;
        if (/留言|消息|输入|发送|聊|回复/i.test(attrs)) score += 20;
        else if (/message|msg|chat|editor|reply/i.test(cls)) score += 8;
        if (el.tagName === 'TEXTAREA' || el.isContentEditable) score += 5;
        if (el.tagName === 'INPUT') score -= 1;
        if (score > bestScore) { bestScore = score; best = el; }
      }
    }
    return best;
  }

  function fillMessageInput(el, text, html) {
    if (el.tagName === 'INPUT' || el.tagName === 'TEXTAREA') {
      fill(el, text);
      return true;
    }
    if (el.isContentEditable) {
      el.focus();
      try {
        var range = document.createRange();
        range.selectNodeContents(el);
        var sel = window.getSelection();
        sel.removeAllRanges();
        sel.addRange(range);
        var ok = false;
        if (html) {
          try { ok = document.execCommand('insertHTML', false, html); } catch (e) {}
        }
        if (!ok) ok = document.execCommand('insertText', false, text);
        if (!ok) el.textContent = text;
      } catch (e) {
        el.textContent = text;
      }
      el.dispatchEvent(new Event('input', { bubbles: true }));
      return true;
    }
    return false;
  }

  function observeInput(finder, finish) {
    try {
      var mo = new MutationObserver(function () {
        var inp = finder();
        if (inp) { mo.disconnect(); finish(inp); }
      });
      mo.observe(document.documentElement, { childList: true, subtree: true });
      setTimeout(function () { mo.disconnect(); }, 55000);
    } catch (e) {}
  }
})();
