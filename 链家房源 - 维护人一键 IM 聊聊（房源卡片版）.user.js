// ==UserScript==
// @name         链家房源 - 维护人一键 IM 聊聊（房源卡片版）
// @namespace    https://house.link.lianjia.com/
// @version      2.2.1
// @description  在维护人名字后加【去IM聊聊】按钮，弹出房源卡片预览，一键带入后打开 IM 转发框并自动填同事工号；发完卡片自动拉起聊天窗口继续聊。
// @author       有你真好
// @match        https://house.link.lianjia.com/housedel/view*
// @match        https://im.ke.com/*
// @grant        GM_setValue
// @grant        GM_getValue
// @grant        GM_addStyle
// @grant        GM_registerMenuCommand
// @run-at       document-idle
// @updateURL    https://cdn.jsdelivr.net/gh/m16yjq/script@main/链家房源 - 维护人一键 IM 聊聊（房源卡片版）.user.js
// @downloadURL  https://cdn.jsdelivr.net/gh/m16yjq/script@main/链家房源 - 维护人一键 IM 聊聊（房源卡片版）.user.js
// ==/UserScript==

(function () {
  'use strict';

  var TAG = '[IM聊聊]';
  var KEY_ID = 'im_chat_emp_id';        // 转发框要填的工号
  var KEY_TS = 'im_chat_ts';
  var KEY_CHAT_ID = 'im_chat_live_id';  // 发完卡片后聊天窗口要定位的工号
  var KEY_CHAT_TS = 'im_chat_live_ts';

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
      // 转发框每次开新窗口，先关掉上一个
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
   * IM 页：分两种模式
   *  - 带 transmitHousingData 参数 → 转发框模式：填工号 + 监听发送
   *  - 不带参数 → 聊天模式：填工号到主页搜索框，用户点头像进聊天
   * ========================================================== */
  if (location.hostname === 'im.ke.com') {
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
      '#im-preview{position:fixed;right:24px;bottom:24px;z-index:2147483647;width:320px;',
      'background:#fff;border:1px solid #e0e0e0;border-radius:10px;box-shadow:0 6px 24px rgba(0,0,0,.2);',
      'font:13px/1.6 -apple-system,"Microsoft YaHei",sans-serif;color:#333;overflow:hidden}',
      '#im-preview .im-pv-head{padding:9px 12px;background:#f5f5f5;border-bottom:1px solid #eee;',
      'font-weight:600;display:flex;justify-content:space-between;align-items:center}',
      '#im-preview .im-pv-x{cursor:pointer;font-size:18px;color:#999;line-height:1}',
      '#im-preview .im-pv-card{display:flex;gap:10px;padding:12px}',
      '#im-preview .im-pv-img{width:96px;height:72px;object-fit:cover;border-radius:4px;background:#eee;flex:none}',
      '#im-preview .im-pv-info{flex:1;min-width:0}',
      '#im-preview .im-pv-name{font-weight:600;font-size:13px;line-height:1.4;max-height:2.8em;overflow:hidden}',
      '#im-preview .im-pv-desc{color:#888;font-size:12px;margin-top:4px}',
      '#im-preview .im-pv-price{color:#ff4d4f;font-weight:700;font-size:15px;margin-top:4px}',
      '#im-preview .im-pv-btns{padding:0 12px 12px;display:flex;gap:8px}',
      '#im-preview .im-pv-btns button{flex:1;padding:7px 0;border:0;border-radius:5px;cursor:pointer;font-size:13px}',
      '#im-preview .im-pv-ok{background:#00ae66;color:#fff}',
      '#im-preview .im-pv-chat{background:#2b6cb0;color:#fff}',
      '#im-preview .im-pv-no{background:#f0f0f0;color:#555}',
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

    function buildImUrl(data) {
      return 'https://im.ke.com/?transmitHousingData=' + encodeURIComponent(JSON.stringify(data));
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
      if (/^\d{6,10}$/.test(id)) { showPreview(id); return; }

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
          showPreview(found);
        } else {
          var manual = (prompt('未能自动读取工号。请先点开同事名片查看“系统号”，再输入：', '') || '').trim();
          if (/^\d{6,10}$/.test(manual)) {
            link.setAttribute('data-emp-id', manual);
            showPreview(manual);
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

    // 房源卡片预览浮窗
    var preview = null;
    function showPreview(empId) {
      var data = buildCardData();
      if (preview) preview.remove();
      preview = document.createElement('div');
      preview.id = 'im-preview';
      var desc = [data.houseBedroomCount + '室' + data.houseHallCount + '厅',
                  data.area + '㎡', data.orientation].filter(Boolean).join(' | ');
      var priceText = data.price ? (Math.round(data.price / 10000) + '万') : '';
      var imgHtml = data.houseImgUrl
        ? '<img class="im-pv-img" src="' + data.houseImgUrl.replace(/"/g, '&quot;') + '" onerror="this.style.visibility=\'hidden\'">'
        : '<div class="im-pv-img"></div>';
      preview.innerHTML =
        '<div class="im-pv-head">发给同事的房源卡片<span class="im-pv-x">×</span></div>' +
        '<div class="im-pv-card">' + imgHtml +
          '<div class="im-pv-info">' +
            '<div class="im-pv-name">' + escapeHtml(data.houseName || '(无标题)') + '</div>' +
            '<div class="im-pv-desc">' + escapeHtml(desc) + '</div>' +
            '<div class="im-pv-price">' + escapeHtml(priceText) + '</div>' +
          '</div>' +
        '</div>' +
        '<div class="im-pv-btns">' +
          '<button type="button" class="im-pv-chat">直接聊天</button>' +
          '<button type="button" class="im-pv-ok">一键带入卡片</button>' +
          '<button type="button" class="im-pv-no">放弃</button>' +
        '</div>';
      document.body.appendChild(preview);

      function close() { if (preview) { preview.remove(); preview = null; } }
      preview.querySelector('.im-pv-x').addEventListener('click', close);
      preview.querySelector('.im-pv-no').addEventListener('click', close);

      // 直接聊天：不发卡片，打开普通 IM 聊天窗口并定位该同事
      preview.querySelector('.im-pv-chat').addEventListener('click', function () {
        GM_setValue(KEY_CHAT_ID, empId);
        GM_setValue(KEY_CHAT_TS, Date.now());
        log('直接聊天，打开聊天窗口, 工号:', empId);
        openImWindow('https://im.ke.com/', 'im_chat_live');
        close();
      });

      // 一键带入卡片：打开带房源卡片的转发框，发送后再自动拉起聊天窗口
      preview.querySelector('.im-pv-ok').addEventListener('click', function () {
        GM_setValue(KEY_ID, empId);
        GM_setValue(KEY_TS, Date.now());
        var url = buildImUrl(data);
        log('打开 IM 转发框, 工号:', empId, 'URL:', url);
        openImWindow(url);
        close();
      });
    }

    function escapeHtml(s) {
      return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;')
        .replace(/>/g, '&gt;').replace(/"/g, '&quot;');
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
   * IM 页逻辑
   * -------------------------------------------------------- */
  function runImSide() {
    var isForward = location.search.indexOf('transmitHousingData') !== -1;
    if (isForward) {
      runForwardMode();
    } else {
      runChatMode();
    }
  }

  // 模式一：转发框（带房源卡片参数）
  function runForwardMode() {
    var id = GM_getValue(KEY_ID, '');
    var ts = GM_getValue(KEY_TS, 0);
    log('转发框启动, id=', id, 'ts=', ts);
    if (!id || Date.now() - ts > 5 * 60 * 1000) return;

    waitForSearchInput(function (input) {
      if (!input) { log('未找到转发搜索框'); return; }
      fill(input, id);
      GM_setValue(KEY_ID, '');
      log('已在转发框填入工号:', id);
      watchSend(id);
    });
  }

  // 监听「发送」按钮：用户点发送的瞬间，打开普通聊天窗口并定位同事
  // 用捕获阶段 + 精确文本匹配，确保页面自身处理/关闭窗口之前先执行
  function watchSend(id) {
    document.addEventListener('click', function (e) {
      var t = e.target;
      for (var i = 0; i < 6 && t; i++) {
        var txt = (t.textContent || '').trim();
        // 「发送」按钮的 textContent 精确为“发送”；父元素会含其它文字，不会误匹配
        if (/^发\s*送$/.test(txt)) {
          log('检测到点击发送，拉起聊天窗口, 工号:', id);
          GM_setValue(KEY_CHAT_ID, id);
          GM_setValue(KEY_CHAT_TS, Date.now());
          // 用户手势内打开，不会被弹窗拦截；固定名复用同一聊天窗口
          openImWindow('https://im.ke.com/', 'im_chat_live');
          return;
        }
        t = t.parentElement;
      }
    }, true);
    log('已挂发送监听');
  }

  // 模式二：聊天窗口（不带参数）——填工号到主页搜索框，由用户手动点头像进会话
  function runChatMode() {
    var id = GM_getValue(KEY_CHAT_ID, '');
    var ts = GM_getValue(KEY_CHAT_TS, 0);
    log('聊天窗口启动, id=', id, 'ts=', ts);
    if (!id || Date.now() - ts > 5 * 60 * 1000) return;

    waitForChatSearch(function (input) {
      if (!input) { log('未找到聊天页搜索框'); return; }
      fill(input, id);
      GM_setValue(KEY_CHAT_ID, '');
      log('聊天窗口已定位同事工号:', id);
    });
  }

  // 转发框搜索框：placeholder「搜索姓名/工号」或「给对方留言」之前的搜索框
  function waitForSearchInput(cb) {
    var done = false;
    function finish(inp) { if (done) return; done = true; cb(inp); }
    var n = 0;
    (function tryIt() {
      var inp = findForwardInput();
      if (inp) { finish(inp); return; }
      if (n++ > 250) { finish(null); return; }
      setTimeout(tryIt, 200);
    })();
    observeInput(findForwardInput, finish);
  }

  function findForwardInput() {
    var inputs = document.querySelectorAll('input');
    for (var i = 0; i < inputs.length; i++) {
      var ph = (inputs[i].placeholder || '');
      if (/搜索姓名|工号/.test(ph) && visible(inputs[i])) return inputs[i];
    }
    return null;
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
      var ph = (inputs[i].placeholder || '').trim();
      if (ph === '搜索' && visible(inputs[i])) return inputs[i];
    }
    return null;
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
