// ==UserScript==
// @name         房源批量分享给客户
// @version      9.7.3
// @description  房源列表页 / 地图找房页勾选多套后（地图页支持无链接卡片，多路探测）：在火石物料页内模拟点击「分享至手机」，取回官方生成的批量分享二维码（Link APP 扫码即分享多套房源，含实勘图）；另可勾选房源一键导出对比表（Excel，含户型图）；批量加关注/取消关注直连真实接口 4 并发，已关注跳过并记录状态到 localStorage
// @author       有你真好
// @match        https://house.link.lianjia.com/search/sale/*
// @match        https://house.link.lianjia.com/search/sale
// @match        https://house.link.lianjia.com/search/sale/mapSearch
// @match        https://flint.lianjia.com/*
// @run-at       document-idle
// @grant        GM_xmlhttpRequest
// @grant        GM_setClipboard
// @connect      flint.lianjia.com
// @updateURL    https://cdn.jsdelivr.net/gh/m16yjq/script@main/房源批量分享给客户.user.js
// @downloadURL  https://cdn.jsdelivr.net/gh/m16yjq/script@main/房源批量分享给客户.user.js
// ==/UserScript==

(function () {
  'use strict';

  /* ---- 统一元信息与内置 MD 使用说明 ---- */
  const SCRIPT_VERSION = '9.7.3';
  const SCRIPT_AUTHOR = '有你真好';
  const SCRIPT_UPDATED = '2026年12月27日 16:35';
  const metaLine = () => `v${SCRIPT_VERSION} · 作者：${SCRIPT_AUTHOR} · 更新于 ${SCRIPT_UPDATED}`;
  const USAGE_ICON = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAABYAAAAWCAYAAADEtGw7AAADNElEQVR4AbSUSWiTURDHZ977TE2qdavUtrQFixUlFUQRrQjSiwcFQW+KoBdFQfTgviGo4AKCigsuF/WmHvTghiAetLfWirVim2pLVLrbxjRN8t6M81nSNP1SAoIf8zLzZv7v97285VPwn56JwFgEkF/mOKuqtb6/UelvJ5SOX0RFx5QeXqucL/Md51QJQLnMKysjWxJLAUrL/P5zm0A9v0+0+RrZit1kfVuYcA/ZvFtk510mPrpAOc+qHGelwH3SMswDDgDMKQsELh2fU7xzz/SCQCkzaBmCY5oPGJaQxRtMC5cSPyh2nOVSzjAPWESbthcWrl+2qFpNGhjIEI/vzGCCA8xFFcx7x9c84PmIW2uDQa1fvQJMJsfrPf0SgQcZascXPOAqxCpfSwtgNDqqNRL1AkKXtITEY81dohnAU8bm3NgDZkvgtLW5tb/Nym8YMXFS6eb9SjdKHCfJpcyNfwL2p/op7wHXAzT0kOyYKNxBPYB0E3WoTsGudsQrLaAywM2ouR7hscgzzAMOIezbi6rpjtJD91DHTisdeqrxOhPULmY6FATKdwe5L/2sFJ8AbghbezaDKh1XIy5tP4x5V0dm9UWyNWfZ1jwntaGYYNkV4INniCpLmDWL/LXSZgfik49M6wcBQpLKMA9YqhQB6O0CaOwGeF+eh4kVs2bWBCsrfX4ERBF0oOILCI9kptv6AMKSct8lLm3ZwOkqgJJnVtG0goKAIHFk6aER0WoLd+WUyxzGytNxLjCi1v7JxBpjsdFRjkSo5fqJn8hygTkej0f6u3uGY3IL3aOXFJKcZWsRPX9fSqOWC0zDyWT7y2j05YPo0K8XqOwTpSMPERuixrQKxT0c4ryWCwyy3f1h5Jt3gRtvI8avIn5oQjjyaWTT/h0sc8krys9fd6SifPEFhXlHiRbJd3jtbAB3qaWc3VT2dDorH4FAqd9fvYC5YC6RXsI8da6lNYUAU9Mqb5QTLAITiUR6Yp2dDETwGwH6FHbIpZA99AJTGRmXCrN7AQyG4/HbpxKJpqtKm8NaN31FPP8dQErZx7jZnGARmZAxb58aU32S7KRnxgRbjXkjeffkictufwAAAP//GGaOAgAAAAZJREFUAwDIQTM8r8dTxwAAAABJRU5ErkJggg==';
  const USAGE_MD = [
    '# 房源批量分享给客户 · 使用说明',
    '%META%',
    '',
    '## 功能一览',
    '- **批量分享码**：在房源列表页或地图找房页勾选多套后，打开火石物料页模拟点击「分享至手机」，取回官方生成的批量分享二维码，Link APP 扫码即可把多套房源（含实勘图）发给客户。',
    '- **导出对比表**：把勾选房源一键导出 Excel 对比表（含户型图）。',
    '- **批量关注**：直连真实接口 4 并发，自动跳过已关注并记录状态到本地；支持「取消刚才的关注」。',
    '- **悬停工具栏**：右下角蓝色圆球显示已选套数，划过展开面板，圆球可拖动且位置会被记住。',
    '',
    '## 快速开始',
    '1. 在房源列表页 / 地图找房页勾选要分享的房源（地图页无链接卡片也能识别）。',
    '2. 鼠标划到右下角「批量分享」圆球，点「生成批量分享码」。',
    '3. 用 Link APP 扫官方二维码发给客户；需要留档时点「导出对比表」。',
    '',
    '## 注意事项',
    '- 生成分享码依赖登录与火石物料页，请保持登录状态并允许弹窗。',
    '- 关注/取消关注会真实改动账号数据；「清空已选」只清勾选，不影响已关注状态。'
  ].join('\n');
  const uEsc = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, (c) => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
  }[c]));
  const uInline = (s) => uEsc(s).replace(/`([^`]+)`/g, '<code>$1</code>').replace(/\*\*([^*]+)\*\*/g, '<b>$1</b>');
  function renderUsageMD(md) {
    return String(md || '').split(/\r?\n/).map((line) => {
      if (!line.trim()) return '';
      const h = line.match(/^(#{1,3})\s+(.*)$/);
      if (h) return `<h${h[1].length}>${uInline(h[2])}</h${h[1].length}>`;
      const li = line.match(/^\s*[-*]\s+(.*)$/);
      if (li) return `<div class="u-li">• ${uInline(li[1])}</div>`;
      const num = line.match(/^\s*(\d+)\.\s+(.*)$/);
      if (num) return `<div class="u-li">${num[1]}. ${uInline(num[2])}</div>`;
      return `<p>${uInline(line)}</p>`;
    }).join('');
  }
  let uBox = null, uTimer = null, uPinned = false, uStyleReady = false;
  function ensureUsageStyle() {
    if (uStyleReady) return;
    uStyleReady = true;
    const st = document.createElement('style');
    st.textContent = [
      '#lbs-usage-box{position:fixed;right:24px;bottom:24px;z-index:100000;width:min(460px,calc(100vw - 32px));max-height:76vh;overflow:auto;',
      ' background:#fff;color:#1f2937;border:1px solid #e2e8f0;border-radius:12px;box-shadow:0 18px 48px rgba(15,23,42,.22);',
      ' font:13px/1.65 -apple-system,"Microsoft YaHei",sans-serif;display:none}',
      '#lbs-usage-box .u-hd{position:sticky;top:0;display:flex;align-items:center;justify-content:space-between;',
      ' padding:10px 16px;background:#f8fafc;border-bottom:1px solid #e2e8f0}',
      '#lbs-usage-box .u-hd b{font-size:14px;color:#14263f}',
      '#lbs-usage-box .u-close{border:1px solid #e2e8f0;background:#fff;color:#475569;border-radius:6px;padding:3px 10px;font:inherit;font-size:12px;cursor:pointer}',
      '#lbs-usage-box .u-bd{padding:14px 16px}',
      '#lbs-usage-box h1{font-size:16px;margin:0 0 4px;color:#14263f}',
      '#lbs-usage-box h2{font-size:13px;margin:14px 0 6px;color:#1d4ed8;border-bottom:1px dashed #dbe3ec;padding-bottom:4px}',
      '#lbs-usage-box p{margin:6px 0;font-size:12px;color:#475569}',
      '#lbs-usage-box .u-li{margin:4px 0;font-size:12.5px;color:#334155}',
      '#lbs-usage-box code{background:#f1f5f9;color:#1d4ed8;padding:1px 5px;border-radius:4px;font:12px Consolas,monospace}',
      '#lbs-usage-box b{color:#14263f}',
      '#lbs-toolbar .lbs-head{flex-wrap:wrap;row-gap:4px}',
      '#lbs-toolbar .lbs-meta{font-size:10px;color:#909399;font-weight:400;flex-basis:100%;white-space:nowrap}',
      '#lbs-toolbar .lbs-head .lbs-usage-btn{box-sizing:border-box;display:inline-flex;align-items:center;justify-content:center;',
      ' width:22px!important;height:22px!important;min-width:22px!important;max-width:22px!important;min-height:22px!important;max-height:22px!important;',
      ' padding:0;border:0;border-radius:50%;background:transparent;background-size:20px 20px;background-repeat:no-repeat;background-position:center;',
      ' margin-left:auto;font-size:0!important;line-height:0;color:transparent;cursor:pointer;flex:none;transition:opacity .15s}',
      '#lbs-toolbar .lbs-head .lbs-usage-btn:hover,#lbs-toolbar .lbs-head .lbs-usage-btn:focus-visible{opacity:.82;outline:none}'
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
      uBox.id = 'lbs-usage-box';
      uBox.innerHTML = '<div class="u-hd"><b>使用说明</b><button type="button" class="u-close">关闭</button></div><div class="u-bd"></div>';
      document.body.appendChild(uBox);
      uBox.addEventListener('mouseenter', () => { if (uTimer) clearTimeout(uTimer); });
      uBox.addEventListener('mouseleave', () => { if (!uPinned) uTimer = setTimeout(hideUsage, 180); });
      uBox.querySelector('.u-close').addEventListener('click', hideUsage);
      document.addEventListener('keydown', (e) => { if (e.key === 'Escape') hideUsage(); });
    }
    uBox.querySelector('.u-bd').innerHTML = renderUsageMD(USAGE_MD.replace('%META%', metaLine()));
    uBox.style.display = 'block';
  }
  function bindUsageBtn(btn) {
    btn.textContent = '';
    btn.setAttribute('aria-label', '使用说明');
    btn.style.backgroundImage = 'url("' + USAGE_ICON + '")';
    ensureUsageStyle();
    btn.addEventListener('mouseenter', () => showUsage(false));
    btn.addEventListener('mouseleave', () => { if (!uPinned) uTimer = setTimeout(hideUsage, 180); });
    btn.addEventListener('click', (e) => { e.stopPropagation(); showUsage(true); });
  }

  // ---------- 状态与常量 ----------
  const STATE = { busy: false, checkedMap: new Map() };
  const SEL = {
    tableRow: 'table tr',
    rowLink: 'a[href*="housedelCode="]',
    colCover: 'td.reconfig-list-name',
    colCommunity: 'td.reconfig-community-name',
    rowCommunityName: 'a.community-name',
    colLayout: 'td.reconfig-unit-type',
    colArea: 'td.reconfig-area-size',
    colPrice: 'td.reconfig-total-price',
    colFloor: 'td.reconfig-floor',
    colOrientation: 'td.reconfig-orientation',
  };
  // 地图找房页（/search/sale/mapSearch）左侧房源列表是 div 卡片，不是 table 行。
  // 该页 DOM 结构由多套结构特征交叉推断，不依赖具体 class 名：
  //   · 卡片：同时含「房源编号链接」与「单价(元/平)」文本的最近公共容器
  //   · 排序标签栏：最新/按总价/按面积/按居室/按评分 这一排
  const MAP_SEL = {
    // 单价文本特征：xxx元/平
    unitPriceRe: /(\d[\d.]*)\s*元\s*\/\s*平/,
    // 总价文本特征：xxx万
    totalPriceRe: /(\d[\d.]*)\s*万/,
    // 兜底：相邻节点无分隔符时，户型尾数会与面积粘连（如 "1-1-1-142.42㎡"）。
    // 这时前 3 组是准确的，第 4 组只取 1 位（常见取值 1/2/3/4）。
    layoutDashLoose: /(?<![\d.])(\d{1,2})-(\d{1,2})-(\d{1,2})-(\d)(?=\d*\.\d|\D|$)/,
    layoutRoomRe: /(?<![\d.])(\d{1,2})\s*室\s*(\d{1,2})\s*厅/,
    // 面积特征：xx.xx㎡ / xx.xx平米 / xx.xx平
    // 同样要求数字前后不是数字/小数点，避免把户型尾数或价格吸进来
    areaRe: /(?<![\d.])(\d{1,4}(?:\.\d{1,2})?)\s*(?:㎡|平米|平)(?![\d])/,
    // 朝向特征：南/北/东/西 组合
    orientationRe: /(东南|西南|东北|西北|南北|东西|南北向)?\s*朝?\s*([南北东西])/,
    // 标签（VR房/地铁/新上房源/电梯房/满五…）
    tagRe: /(VR房|VR|地铁|新上房源|新上|电梯房|电梯|满五|满二|满五唯一|房本在手|随时看房|随时看|南北通|近地铁|看房方便|外网已呈现|已报备|满五年)/,
  };
  const CB_TH_CLS = 'lbs-cb-th';
  const CB_TD_CLS = 'lbs-cb-td';
  // 地图找房卡片上的复选框容器（与列表页的 CB_TD_CLS 区分，避免两套逻辑互相清理勾选）
  const CB_CARD_CLS = 'lbs-cb-card';

/* ==========================================================================
   极简 XLSX 生成器（纯 JS，无外部依赖）
   - 支持：多表头、公式、数字、文本、列宽、冻结首行
   - 支持：把远程图片转成 base64 后嵌入单元格（drawing + media）
   产出：标准 .xlsx（zip）二进制，可用 Excel / WPS / openpyxl 直接打开
   ========================================================================== */
(function (root) {
  'use strict';

  // ---------- CRC32 ----------
  var CRC_TABLE = (function () {
    var t = new Uint32Array(256);
    for (var n = 0; n < 256; n++) {
      var c = n;
      for (var k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
      t[n] = c >>> 0;
    }
    return t;
  })();
  function crc32(buf) {
    var c = 0xFFFFFFFF;
    for (var i = 0; i < buf.length; i++) c = CRC_TABLE[(c ^ buf[i]) & 0xFF] ^ (c >>> 8);
    return (c ^ 0xFFFFFFFF) >>> 0;
  }

  // ---------- UTF-8 编码 ----------
  function utf8(str) {
    if (typeof TextEncoder !== 'undefined') return new TextEncoder().encode(str);
    var out = [];
    for (var i = 0; i < str.length; i++) {
      var c = str.charCodeAt(i);
      if (c < 0x80) out.push(c);
      else if (c < 0x800) out.push(0xC0 | (c >> 6), 0x80 | (c & 0x3F));
      else if (c >= 0xD800 && c <= 0xDBFF && i + 1 < str.length) {
        var c2 = str.charCodeAt(++i);
        var cp = 0x10000 + ((c - 0xD800) << 10) + (c2 - 0xDC00);
        out.push(0xF0 | (cp >> 18), 0x80 | ((cp >> 12) & 0x3F), 0x80 | ((cp >> 6) & 0x3F), 0x80 | (cp & 0x3F));
      } else out.push(0xE0 | (c >> 12), 0x80 | ((c >> 6) & 0x3F), 0x80 | (c & 0x3F));
    }
    return new Uint8Array(out);
  }

  // ---------- ZIP 写入（store 模式，无压缩，兼容性最好） ----------
  function zip(files) {
    var chunks = [], central = [], offset = 0;
    for (var i = 0; i < files.length; i++) {
      var f = files[i];
      var nameBytes = utf8(f.name);
      var data = f.data;
      var crc = crc32(data);
      var size = data.length;
      // local file header
      var lh = new Uint8Array(30 + nameBytes.length);
      var dv = new DataView(lh.buffer);
      dv.setUint32(0, 0x04034b50, true);
      dv.setUint16(4, 20, true);       // version needed
      dv.setUint16(6, 0x0800, true);   // flag: UTF-8 name
      dv.setUint16(8, 0, true);        // method: store
      dv.setUint16(10, 0, true);       // time
      dv.setUint16(12, 0x21, true);    // date (1996-01-01)
      dv.setUint32(14, crc, true);
      dv.setUint32(18, size, true);
      dv.setUint32(22, size, true);
      dv.setUint16(26, nameBytes.length, true);
      dv.setUint16(28, 0, true);
      lh.set(nameBytes, 30);
      chunks.push(lh); chunks.push(data);
      // central directory
      var cd = new Uint8Array(46 + nameBytes.length);
      var cv = new DataView(cd.buffer);
      cv.setUint32(0, 0x02014b50, true);
      cv.setUint16(4, 20, true);
      cv.setUint16(6, 20, true);
      cv.setUint16(8, 0x0800, true);
      cv.setUint16(10, 0, true);
      cv.setUint16(12, 0, true);
      cv.setUint16(14, 0x21, true);
      cv.setUint32(16, crc, true);
      cv.setUint32(20, size, true);
      cv.setUint32(24, size, true);
      cv.setUint16(28, nameBytes.length, true);
      cv.setUint16(30, 0, true);
      cv.setUint16(32, 0, true);
      cv.setUint16(34, 0, true);
      cv.setUint16(36, 0, true);
      cv.setUint32(38, 0, true);
      cv.setUint32(42, offset, true);
      cd.set(nameBytes, 46);
      central.push(cd);
      offset += lh.length + size;
    }
    var cdSize = 0;
    for (var j = 0; j < central.length; j++) cdSize += central[j].length;
    var end = new Uint8Array(22);
    var ev = new DataView(end.buffer);
    ev.setUint32(0, 0x06054b50, true);
    ev.setUint16(8, files.length, true);
    ev.setUint16(10, files.length, true);
    ev.setUint32(12, cdSize, true);
    ev.setUint32(16, offset, true);
    var all = [].concat(chunks, central, [end]);
    var total = 0;
    for (var m = 0; m < all.length; m++) total += all[m].length;
    var out = new Uint8Array(total);
    var pos = 0;
    for (var n = 0; n < all.length; n++) { out.set(all[n], pos); pos += all[n].length; }
    return out;
  }

  function xmlEsc(s) {
    return String(s)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/'/g, '&apos;')
      // 去掉 XML 非法控制字符
      .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '');
  }

  function colName(n) {   // 1 -> A
    var s = '';
    while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }

  /**
   * sheets: [{ name, cols:[{w:number}], rows:[ [cell,...] ] }]
   * cell: {t:'s'|'n'|'f', v:value, f:'FORMULA'}  简单写法：直接传字符串/数字也行
   */
  function build(sheets, images) {
    var files = [];
    images = images || [];

    // 预先分配 media 序号（按 sheet 出现顺序）
    var mediaFiles = [];
    var drawingXmls = [];

    // ---- sheet xml ----
    var sheetXmls = [];
    for (var si = 0; si < sheets.length; si++) {
      var sh = sheets[si];
      var rowsXml = '';
      for (var r = 0; r < sh.rows.length; r++) {
        var row = sh.rows[r];
        var cells = '';
        // 行高：sh.rowHeights[r]（单位 pt），缺省用默认行高
        var rowH = (sh.rowHeights && sh.rowHeights[r]) || null;
        for (var c = 0; c < row.length; c++) {
          var cell = row[c];
          if (cell === null || cell === undefined) continue;
          // ref 必须在所有分支之前算好：var 是函数级作用域，
          // 之前若在图片单元格分支里 continue，ref 会残留上一轮的旧值，
          // 导致后续单元格写出重复的 r 坐标（Excel 会因此错位解析整行）。
          var ref = colName(c + 1) + (r + 1);
          // 带样式的空字符串：只写单元格框架（保留居中格式），不写值
          if (cell === '') {
            cells += '<c r="' + ref + '" s="' + (typeof row[c] === 'object' && row[c] && row[c].s !== undefined ? row[c].s : 4) + '"/>';
            continue;
          }
          var isFormula = false, fml = '', val = cell, style = '';
          if (typeof cell === 'object') {
            if (cell.f !== undefined) { isFormula = true; fml = cell.f; }
            if (cell.v !== undefined) val = cell.v;
            if (cell.s !== undefined) style = cell.s;
            if (cell.img !== undefined) {
              // 图片单元格：写锚点记录，稍后进 drawing。
              // 同时补一个空的 <c> 框架，让这一列在 XML 里位置正确（不写会被 Excel 跳列）。
              if (!sh._imgs) sh._imgs = [];
              sh._imgs.push({ row: r, col: c, idx: cell.img });
              cells += '<c r="' + ref + '"' + (style ? ' s="' + style + '"' : '') + '/>';
              continue;
            }
          }
          if (isFormula) {
            cells += '<c r="' + ref + '"' + (style ? ' s="' + style + '"' : '') + '><f>' + xmlEsc(fml) + '</f></c>';
          } else if (typeof val === 'number' && isFinite(val)) {
            cells += '<c r="' + ref + '"' + (style ? ' s="' + style + '"' : '') + '><v>' + val + '</v></c>';
          } else {
            cells += '<c r="' + ref + '" t="inlineStr"' + (style ? ' s="' + style + '"' : '') + '><is><t xml:space="preserve">' + xmlEsc(val) + '</t></is></c>';
          }
        }
        rowsXml += '<row r="' + (r + 1) + '"' + (rowH ? ' ht="' + rowH + '" customHeight="1"' : '') + '>' + cells + '</row>';
      }
      var colsXml = '';
      if (sh.cols && sh.cols.length) {
        colsXml = '<cols>' + sh.cols.map(function (c, i) {
          return '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + (c && c.w ? c.w : 12) + '" customWidth="1"/>';
        }).join('') + '</cols>';
      }
      var pane = sh.freeze !== false
        ? '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>'
        : '';
      sheetXmls.push('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        + '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
        + ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        + pane + '<cols>' + colsXml.replace(/^<cols>|<\/cols>$/g, '') + '</cols>'
        + '<sheetData>' + rowsXml + '</sheetData>'
        + (sh._imgs && sh._imgs.length ? '<drawing r:id="rIdDrw1"/>' : '')
        + '</worksheet>');
    }

    // ---- 图片二进制 & drawing ----
    for (var d = 0; d < sheets.length; d++) {
      var s2 = sheets[d];
      if (!s2._imgs || !s2._imgs.length) { drawingXmls.push(null); continue; }
      var anchors = '';
      for (var k = 0; k < s2._imgs.length; k++) {
        var im = s2._imgs[k];
        var img = images[im.idx];
        // 显示尺寸（EMU）：默认 3.2cm x 2.4cm，可按图片原始比例覆盖
        var cx = 1219200, cy = 914400;
        if (img) {
          if (img.cx) cx = img.cx;
          if (img.cy) cy = img.cy;
        }
        anchors += '<xdr:oneCellAnchor>'
          + '<xdr:from><xdr:col>' + im.col + '</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>' + im.row + '</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>'
          + '<xdr:ext cx="' + cx + '" cy="' + cy + '"/>'
          + '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="' + (k + 1) + '" name="Pic' + (k + 1) + '"/><xdr:cNvPicPr/></xdr:nvPicPr>'
          + '<xdr:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rId' + (k + 1) + '"/>'
          + '<a:stretch xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:fillRect/></a:stretch></xdr:blipFill>'
          + '<xdr:spPr><a:xfrm xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:off x="0" y="0"/><a:ext cx="' + cx + '" cy="' + cy + '"/></a:xfrm>'
          + '<a:prstGeom xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>'
          + '</xdr:pic><xdr:clientData/></xdr:oneCellAnchor>';
      }
      drawingXmls.push('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        + '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"'
        + ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        + anchors + '</xdr:wsDr>');
      // 收集该 sheet 需要的图片（按出现顺序编号，与 drawing rels 一致）
      s2._imgs.forEach(function (im) {
        var img = images[im.idx];
        if (!img) return;
        if (img._seq === undefined) {
          img._seq = mediaFiles.length + 1;
          mediaFiles.push({ name: 'xl/media/image' + img._seq + '.' + img.ext, b64: img.b64 });
        }
      });
    }

    // ---- 组装所有文件 ----
    var sheetRels = [];
    for (var q = 0; q < sheets.length; q++) {
      var rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + (q + 1) + '.xml"/>';
      if (drawingXmls[q]) {
        rels += '<Relationship Id="rIdDrw1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing' + (q + 1) + '.xml"/>';
      }
      rels += '</Relationships>';
      sheetRels.push(rels);
    }

    // drawing rels：图片与 media 的对应（rId 顺序必须与 drawing xml 里的 r:embed 一致）
    var drawingRels = [];
    for (var w = 0; w < sheets.length; w++) {
      if (!drawingXmls[w]) { drawingRels.push(null); continue; }
      var imgs = sheets[w]._imgs;
      var dl = '';
      for (var z = 0; z < imgs.length; z++) {
        var img2 = images[imgs[z].idx];
        if (!img2 || img2._seq === undefined) continue;
        dl += '<Relationship Id="rId' + (z + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image' + img2._seq + '.' + img2.ext + '"/>';
      }
      drawingRels.push('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + dl + '</Relationships>');
    }

    // styles：0=常规, 1=表头加粗居中, 2=数值两位小数居中, 3=整数居中, 4=文本居中,
    //        5=面积(㎡), 6=价格(万), 7=单价(万) —— 只改显示格式，单元格仍是数字，公式不受影响
    var styles = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
      + '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
      + '<numFmts count="3">'
      + '<numFmt numFmtId="164" formatCode="0.00&quot;㎡&quot;"/>'
      + '<numFmt numFmtId="165" formatCode="0&quot;万&quot;"/>'
      + '<numFmt numFmtId="166" formatCode="0.00&quot;万&quot;"/>'
      + '</numFmts>'
      + '<fonts count="2">'
      + '<font><sz val="11"/><name val="宋体"/></font>'
      + '<font><b/><sz val="11"/><name val="宋体"/></font>'
      + '</fonts>'
      + '<fills count="3"><fill><patternFill patternType="none"/></fill>'
      + '<fill><patternFill patternType="gray125"/></fill>'
      + '<fill><patternFill patternType="solid"><fgColor rgb="FFF2F2F2"/><bgColor indexed="64"/></patternFill></fill></fills>'
      + '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
      + '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
      + '<cellXfs count="8">'
      + '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
      + '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
      + '<xf numFmtId="4" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>'
      + '<xf numFmtId="1" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>'
      + '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
      + '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>'
      + '<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>'
      + '<xf numFmtId="166" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>'
      + '</cellXfs>'
      + '<cellStyles count="1"><cellStyle name="常规" xfId="0" builtinId="0"/></cellStyles>'
      + '</styleSheet>';

    files.push({ name: '[Content_Types].xml', data: utf8(contentTypes(sheets, drawingXmls, mediaFiles)) });
    files.push({ name: '_rels/.rels', data: utf8(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
      + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
      + '</Relationships>') });
    files.push({ name: 'xl/workbook.xml', data: utf8(workbookXml(sheets)) });
    files.push({ name: 'xl/_rels/workbook.xml.rels', data: utf8(workbookRels(sheets.length)) });
    files.push({ name: 'xl/styles.xml', data: utf8(styles) });
    for (var v = 0; v < sheets.length; v++) {
      files.push({ name: 'xl/worksheets/sheet' + (v + 1) + '.xml', data: utf8(sheetXmls[v]) });
      files.push({ name: 'xl/worksheets/_rels/sheet' + (v + 1) + '.xml.rels', data: utf8(sheetRels[v]) });
      if (drawingXmls[v]) {
        files.push({ name: 'xl/drawings/drawing' + (v + 1) + '.xml', data: utf8(drawingXmls[v]) });
        files.push({ name: 'xl/drawings/_rels/drawing' + (v + 1) + '.xml.rels', data: utf8(drawingRels[v]) });
      }
    }
    // media
    for (var mi2 = 0; mi2 < mediaFiles.length; mi2++) {
      files.push({ name: mediaFiles[mi2].name, data: b64ToBytes(mediaFiles[mi2].b64) });
    }

    return { zip: zip(files), images: images, mediaCount: mediaFiles.length };
  }

  function contentTypes(sheets, drawings, media) {
    var ct = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
      + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>'
      + '<Default Extension="jpeg" ContentType="image/jpeg"/>'
      + '<Default Extension="jpg" ContentType="image/jpeg"/>'
      + '<Default Extension="png" ContentType="image/png"/>'
      + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>';
    for (var i = 0; i < sheets.length; i++) {
      ct += '<Override PartName="/xl/worksheets/sheet' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>';
      if (drawings[i]) ct += '<Override PartName="/xl/drawings/drawing' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>';
    }
    ct += '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>';
    ct += '</Types>';
    return ct;
  }
  function workbookXml(sheets) {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
      + '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
      + ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
      + sheets.map(function (s, i) {
        return '<sheet name="' + xmlEsc(s.name || ('Sheet' + (i + 1))) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>';
      }).join('')
      + '</sheets></workbook>';
  }
  function workbookRels(n) {
    var r = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
      + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">';
    for (var i = 1; i <= n; i++) {
      r += '<Relationship Id="rId' + i + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + i + '.xml"/>';
    }
    r += '<Relationship Id="rId' + (n + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>';
    r += '</Relationships>';
    return r;
  }
  function b64ToBytes(b64) {
    var clean = String(b64).replace(/^data:[^,]*,/, '').replace(/\s/g, '');
    var bin = atob(clean);
    var out = new Uint8Array(bin.length);
    for (var i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  }

  root.MiniXLSX = { build: build, b64ToBytes: b64ToBytes, zip: zip };
})(typeof window !== 'undefined' ? window : globalThis);

  // ---------- 工具函数 ----------
  function throttle(fn, ms) {
    let last = 0, timer = null;
    return function (...args) {
      const now = Date.now();
      if (now - last >= ms) {
        last = now;
        fn.apply(this, args);
      } else if (!timer) {
        timer = setTimeout(() => {
          last = Date.now();
          timer = null;
          fn.apply(this, args);
        }, ms - (now - last));
      }
    };
  }

  function toast(msg) {
    const t = document.createElement('div');
    t.textContent = msg;
    Object.assign(t.style, {
      position: 'fixed', top: '80px', left: '50%', transform: 'translateX(-50%)',
      background: 'rgba(0,0,0,.78)', color: '#fff', padding: '8px 18px',
      borderRadius: '6px', fontSize: '13px', zIndex: 99999,
      transition: 'opacity .3s', pointerEvents: 'none'
    });
    document.body.appendChild(t);
    setTimeout(() => { t.style.opacity = '0'; }, 1600);
    setTimeout(() => t.remove(), 2000);
  }

  function poolLimit(taskFns, limit) {
    return new Promise((resolve) => {
      const results = new Array(taskFns.length);
      let next = 0, done = 0;
      const run = () => {
        if (done >= taskFns.length) return resolve(results);
        while (next < taskFns.length && (next - done) < limit) {
          const i = next++;
          Promise.resolve()
            .then(() => taskFns[i]())
            .then(v => { results[i] = { ok: true, v }; })
            .catch(e => { results[i] = { ok: false, e }; })
            .finally(() => { done++; run(); });
        }
      };
      run();
    });
  }

  // ---------- 行数据提取 ----------
  function extractRowInfo(tr) {
    const link = tr.querySelector(SEL.rowLink);
    if (!link) return null;
    const m = (link.getAttribute('href') || '').match(/housedelCode=(\d+)/);
    if (!m) return null;
    const txt = (sel) => {
      const td = tr.querySelector(sel);
      return td ? td.textContent.trim().replace(/\s+/g, ' ') : '';
    };
    const coverImg = tr.querySelector(SEL.colCover + ' img');
    const nameEl = tr.querySelector(SEL.rowCommunityName);
    const layout = txt(SEL.colLayout);
    const orientation = txt(SEL.colOrientation);
    // 户型列格式为「居室-厅-厨-卫」如 "2-2-1-1"，取第一段作为房间数
    const parts = layout.split('-').map(x => parseInt(x, 10));
    const rooms = parts.length && !isNaN(parts[0]) ? parts[0] : 1;
    return {
      communityId: '',   // 列表页无此信息，生成链接前由 flint/houselist 批量补齐
      rooms,
      code: m[1],
      community: nameEl ? nameEl.textContent.trim() : txt(SEL.colCommunity),
      layout: layout,
      area: txt(SEL.colArea),
      price: txt(SEL.colPrice),
      floor: txt(SEL.colFloor),
      orientation: orientation,
      coverImg: coverImg ? (coverImg.getAttribute('src') || '').replace('.280x.', '.600x.') : null,
    };
  }

  // ==========================================================================
  // 地图找房页（/search/sale/mapSearch）房源卡片解析
  //
  // 该页左侧房源列表是 div 卡片，与列表页的 table 行结构完全不同。
  // 由于链家前端 class 名会随版本变动，这里不硬编码任何 class，
  // 而是用「结构特征」定位卡片：
  //   1. 先找到所有带 housedelCode 的链接（房源详情链接）
  //   2. 向上找到同时含「单价文本(元/平)」的最近容器 —— 那就是一张卡片
  //   3. 卡片内的字段全部从其文本按正则抽取
  // 这样即使 class 改名也能继续工作。
  // ==========================================================================
  // 找出承载房源列表的容器。
  //
  // 注意：这里不能简单缓存「第一个链接的某个祖先」——
  // 地图找房是虚拟滚动 + 切小区会重绘，卡片是动态追加的。
  // 若把 scope 缓存成某张卡片内部的节点（比如 .info），
  // 后续追加的房源就不在 scope 里，勾选框永远不再注入。
  // 因此这里取「包含全房源链接的最深公共祖先」：
  // 候选祖先的房源链接数必须等于文档内房源链接总数，
  // 这样追加卡片后 scope 会自动扩展到新的公共容器。
  function findMapPanel() {
    const links = findHouseLinks(document);
    if (!links.length) return null;
    const total = links.length;
    // 取第一个链接的祖先链
    const probe = links[0].link.closest('div,section,aside,ul,main');
    if (!probe) return document.body;
    const ancestors = [];
    let p = probe;
    while (p && p !== document.body) { ancestors.push(p); p = p.parentElement; }
    // 从最深往浅找第一个「链接数 == 总数」的容器
    for (const el of ancestors) {
      if (findHouseLinks(el).length === total) return el;
    }
    return document.body;
  }

  // 从卡片 DOM 抽取文本（去掉多余空白）
  function cardText(card) {
    return (card.textContent || '').replace(/\s+/g, ' ').trim();
  }

  // 去掉小区名后面的板块名。
  // 地图找房卡片里的名称常写成「小区 板块」（如「平和里 人民广场」），
  // 表格里只需要小区本身。规则：按空白切分，只保留第一段；
  // 若第一段本身就带板块后缀（罕见），不做进一步猜测，避免误伤真实小区名。
  function stripBizCircle(name) {
    const s = String(name || '').replace(/\s+/g, ' ').trim();
    if (!s) return '';
    const seg = s.split(' ').filter(Boolean);
    return seg.length > 1 ? seg[0] : s;
  }

  // 从「名称节点」里取出小区名（不要板块名）。
  // 链家的名称节点结构常见两种：
  //   1) <div>上海滩新昌城<span>人民广场</span></div>   → 小区名在前、板块名在后（span 带灰色）
  //   2) <div><span>上海滩新昌城</span><span>人民广场</span></div> → 两个并列 span
  // 两者都应只取「小区名」那一段。判据：
  //   · 若首个子元素是文本节点或带样式的 span/em，且后面还跟着元素 → 取第一段
  //   · 板块名一般字数更少、且常带灰色/浅色样式，作为辅助判断
  function nameFromNode(node) {
    if (!node) return '';
    // 收集「文本片段」：元素子节点各成一段，裸文本节点也各成一段
    const parts = [];
    node.childNodes.forEach(function (ch) {
      if (ch.nodeType === 3) {                       // 文本节点
        const t = (ch.textContent || '').replace(/\s+/g, ' ').trim();
        if (t) parts.push({ text: t, el: null });
      } else if (ch.nodeType === 1) {                // 元素节点
        const t = (ch.textContent || '').replace(/\s+/g, ' ').trim();
        if (t) parts.push({ text: t, el: ch });
      }
    });
    if (!parts.length) {
      return (node.textContent || '').replace(/\s+/g, ' ').trim();
    }
    if (parts.length === 1) {
      // 只有一段：可能整段就是「小区名 板块名」（中间有空格），交给 stripBizCircle
      return stripBizCircle(parts[0].text);
    }
    // 多段：第一段是小区名。
    // 但若第一段带「小区」样式不明显、第二段更像小区名（第一段是序号/标签），则跳过明显非名称的段。
    const isJunk = function (s) {
      if (!s) return true;
      if (/^[\d.]+$/.test(s)) return true;
      if (/^\d+\s*(?:万|元|平|㎡)/.test(s)) return true;
      if (s.length > 20) return true;               // 太长多半是拼起来的整段
      return false;
    };
    for (let i = 0; i < parts.length; i++) {
      if (!isJunk(parts[i].text)) return stripBizCircle(parts[i].text);
    }
    return stripBizCircle(parts[0].text);
  }

  // 从卡片文本里解析出结构化字段
  function parseMapCardFields(card, code) {
    const text = cardText(card);

    // 总价：xxx万（取文本里最靠前、且后面紧跟单价的那个，避免命中「12万参考均价」等噪音）
    const unitPriceM = text.match(MAP_SEL.unitPriceRe);
    let price = '';
    if (unitPriceM) {
      // 从单价位置往前找最近的「xxx万」
      const before = text.slice(0, unitPriceM.index);
      const pm = before.match(/(\d[\d.]*)\s*万/g);
      if (pm && pm.length) price = pm[pm.length - 1].replace(/\s+/g, '');
    }
    if (!price) {
      const pm2 = text.match(MAP_SEL.totalPriceRe);
      if (pm2) price = pm2[1] + '万';
    }

    // 单价：xxx元/平
    const unitPrice = unitPriceM ? unitPriceM[1] : '';

    // 面积 / 户型 / 朝向：逐段判断
    //
    // 关键：先把「户型」从整段文本里剥离出来，再在剩下的文本上找面积。
    // 否则相邻节点粘连时（"1-1-1-142.42㎡"），
    // 面积正则会把户型尾数 + 面积一起当成一个数（142.42），户型也会被截断。
    let area = '';
    let layout = '', rooms = 1;
    let orientation = '';

    // 第一步：剥户型
    let rest = text;
    const dmLoose = text.match(MAP_SEL.layoutDashLoose);
    const rmLoose = text.match(MAP_SEL.layoutRoomRe);
    if (dmLoose) {
      layout = dmLoose[0];
      rooms = parseInt(dmLoose[1], 10) || 1;
      rest = text.replace(dmLoose[0], ' ');
    } else if (rmLoose) {
      layout = rmLoose[0];
      rooms = parseInt(rmLoose[1], 10) || 1;
      rest = text.replace(rmLoose[0], ' ');
    }

    // 第二步：在剩下的文本里逐段找面积 / 朝向
    const restSegs = rest.split(/[|｜\s]+/).filter(function (s) { return s; });
    for (let i = 0; i < restSegs.length; i++) {
      const s = restSegs[i];
      if (!area) {
        const am = s.match(MAP_SEL.areaRe);
        if (am) { area = am[1]; continue; }
      }
      if (!orientation) {
        const om = s.match(MAP_SEL.orientationRe);
        if (om && !/[\d]/.test(s)) { orientation = (om[1] || '') + om[2]; continue; }
      }
    }

    if (!orientation) {
      const om2 = text.match(MAP_SEL.orientationRe);
      if (om2) orientation = (om2[1] || '') + om2[2];
    }

    // 小区名：只要小区本身，不带板块名（如「平和里 人民广场」只取「平和里」）。
    // 先取卡片里最靠前的名称节点文本，再剥掉跟在后面的板块词。
    let community = '';
    // 注意：判断「是不是价格/面积文本」不能用裸的「平」字——
// 小区名本身就常带「平」（平和里、和平小区、平安里…），裸匹配会把小区名整个跳过。
    // 只认带上下文的面积/价格写法：xx万、xx元/平、xx平米、xx㎡。
    const isPriceOrArea = (s) => /\d\s*万/.test(s) || /\d\s*元/.test(s)
      || /\d\s*(?:平米|㎡)/.test(s) || /^[\d.\s]+$/.test(s);
    const anchors = card.querySelectorAll('a');
    for (const a of anchors) {
      const t = (a.textContent || '').replace(/\s+/g, ' ').trim();
      if (!t || t.length > 30) continue;
      if (isPriceOrArea(t)) continue;
      // 名称节点里常常是「小区名 + 板块名」两个子元素并排（如「上海滩新昌城 人民广场」）。
      // 这时两者在 DOM 里是独立节点，卡片上的空格可能只是 CSS 间距、textContent 里并没有空格字符，
      // 所以优先按子元素切：取第一个非空子元素就是小区名。
      community = nameFromNode(a) || t;
      break;
    }
    if (!community) {
      // 没有 <a> 时，先找卡片里「含多个子元素、且第一个子元素像小区名」的节点按元素切
      const nameEls = card.querySelectorAll('div,span,p,h3,h4');
      for (const el of nameEls) {
        const t = (el.textContent || '').replace(/\s+/g, ' ').trim();
        if (!t || t.length > 30) continue;
        if (isPriceOrArea(t)) continue;
        // 有子元素才按元素切（单元素内部再切没意义）
        if (el.children.length >= 1) {
          const nm = nameFromNode(el);
          if (nm && nm.length >= 2 && nm.length <= 20 && !isPriceOrArea(nm)) { community = nm; break; }
        }
      }
    }
    if (!community) {
      // 退化：取第一个不含价格/面积的文本段作为小区名
      const head = text.split(/[|｜]/)[0].trim();
      const seg = head.split(/\s+/).filter(Boolean);
      let pick = '';
      seg.forEach((s) => {
        if (pick) return;
        if (isPriceOrArea(s)) return;
        if (s.length > 20) return;
        pick = s;
      });
      community = pick || head.slice(0, 20);
    }
    // 去掉跟在小区名后面的板块名（「平和里 人民广场」→「平和里」）
    community = stripBizCircle(community);

    // 标签：VR房 / 地铁 / 新上房源 / 电梯房 …
    const tags = [];
    card.querySelectorAll('span,em,i,div,a').forEach((el) => {
      const t = (el.textContent || '').trim();
      if (!t || t.length > 8) return;
      if (el.children.length > 0) return;         // 只取叶子节点
      if (MAP_SEL.tagRe.test(t) && tags.indexOf(t) === -1) tags.push(t);
    });

    // 首图：户型图（卡片左侧）
    let coverImg = null;
    const imgs = card.querySelectorAll('img');
    for (const im of imgs) {
      const src = im.getAttribute('src') || '';
      if (!src) continue;
      if (/^data:/.test(src)) { coverImg = src; break; }
      if (src.indexOf('ljcdn.com') >= 0) {
        coverImg = src.replace('.280x.', '.600x.');
        break;
      }
    }

    return {
      communityId: '',   // 列表页无此信息，生成链接前由 flint/houselist 批量补齐
      rooms: rooms,
      code: code,
      community: community,
      layout: layout,
      area: area,
      price: price,
      floor: '',          // 地图找房卡片不展示楼层
      orientation: orientation,
      coverImg: coverImg,
      unitPrice: unitPrice,
      tags: tags.join(' '),
      _isMap: true,
    };
  }

  // 从一个链接的 href 里解析房源编号。
  // 地图找房页的详情链接有两种形态，都要认：
  //   · /ershoufang/<房源编号>.html              （路径式）
  //   · /house/xxx?...&housedelCode=<房源编号>    （查询参数式）
  function extractHouseCode(href) {
    if (!href) return null;
    const h = String(href);
    let m = h.match(/housedelCode=(\d+)/);
    if (m) return m[1];
    m = h.match(/\/ershoufang\/(\d{6,})\.html/);
    if (m) return m[1];
    m = h.match(/\/(\d{6,})\.html/);
    if (m) return m[1];
    return null;
  }

  // 找出所有指向房源详情的节点。
  // 地图找房页的房源卡片可能不是 <a>（链家 SPA 常用 div + data-* 属性跳转），
  // 所以这里多路探测：
  //   1) <a href> 里带房源编号的
  //   2) 任意元素带 data-houseCode / data-housedelcode / data-house-code 等属性
  //   3) 元素的 id / class 里直接编码了房源编号
  // 返回 [{ node, code }]。找不到编号时 code 为 null（仍返回节点，供上层按文本兜底）。
  function findHouseLinks(scope) {
    const root = scope || document;
    const out = [];
    const attrNames = ['data-housecode', 'data-house-code', 'data-housedelcode',
      'data-housedel-code', 'data-hcode', 'data-id', 'data-houseid', 'data-house-id'];
    root.querySelectorAll('a[href], [data-housecode], [data-house-code], [data-housedelcode],'
      + ' [data-housedel-code], [data-hcode], [data-houseid], [data-house-id]').forEach((el) => {
      let code = null;
      // 1) href
      const href = el.getAttribute && el.getAttribute('href');
      if (href) code = extractHouseCode(href);
      // 2) data-* 属性
      if (!code && el.getAttribute) {
        for (const an of attrNames) {
          const v = el.getAttribute(an);
          if (v && /^\d{6,}$/.test(String(v).trim())) { code = String(v).trim(); break; }
        }
      }
      if (!code) return;
      out.push({ link: el, node: el, code: code });
    });
    return out;
  }

  // 找出所有地图找房房源卡片（去重后按出现顺序）
  function findMapCards() {
    const panel = findMapPanel();
    const scope = panel || document;
    const cards = [];
    const seenCodes = new Set();
    const seenEls = new Set();

    // 主路径：从「房源编号节点」（<a href> / data-* 属性）向上找卡片
    const links = findHouseLinks(scope);
    links.forEach((item) => {
      const code = item.code;
      if (seenCodes.has(code)) return;
      const card = locateCardFromNode(item.link);
      if (!card) return;
      if (seenEls.has(card)) return;
      seenCodes.add(code);
      seenEls.add(card);
      cards.push({ code: code, el: card });
    });

    // 兜底路径：页面里压根没有可识别的房源编号（SPA 用事件跳转时很常见），
    // 改按「视觉特征」找卡片：含户型图 + 含总价(万) + 不含另一张这样的卡片。
    // 编号此时留空，后续取数/生成链接时由火石接口或卡片文本补齐。
    if (!cards.length) {
      collectCardsByVisual(scope).forEach((el) => {
        if (seenEls.has(el)) return;
        seenEls.add(el);
        const code = guessCodeFromCard(el);
        if (code) {
          if (seenCodes.has(code)) return;
          seenCodes.add(code);
        }
        cards.push({ code: code || ('map-' + cards.length), el: el, noCode: !code });
      });
    }
    return cards;
  }

  // 从一个节点向上找到「恰好只装这一套房源」的卡片容器。
  // 判据：容器里同时有单价文本(元/平)和户型图，且不再包含第二个含图的房源块。
  function locateCardFromNode(node) {
    let cur = node.parentElement;
    let guard = 0;
    while (cur && guard < 15) {
      const t = cur.textContent || '';
      const hasPrice = MAP_SEL.unitPriceRe.test(t);
      const hasImg = !!cur.querySelector('img');
      if (hasPrice && hasImg) {
        // 若这一层的下级还存在「另一个同样含图+单价的块」，说明跨卡了，不再向上
        return cur;
      }
      cur = cur.parentElement;
      guard++;
    }
    return null;
  }

  // 视觉特征找卡片：叶子级「含图 + 含总价万」的容器，且不含另一个同类容器。
  function collectCardsByVisual(scope) {
    const out = [];
    const candidates = scope.querySelectorAll('div,li,section,article');
    for (const el of candidates) {
      const t = el.textContent || '';
      if (!MAP_SEL.unitPriceRe.test(t)) continue;      // 必须有单价
      if (!el.querySelector('img')) continue;          // 必须有图
      // 文本长度设上限，避免把整个面板当卡片
      if (t.length > 320) continue;
      // 若其内部还有别的节点也满足「含图 + 含单价」，说明它不是最小卡片
      let hasNested = false;
      const inner = el.querySelectorAll('div,li,section,article');
      for (const c of inner) {
        const ct = c.textContent || '';
        if (MAP_SEL.unitPriceRe.test(ct) && c.querySelector('img') && ct.length <= 320) {
          hasNested = true;
          break;
        }
      }
      if (hasNested) continue;
      out.push(el);
    }
    return out;
  }

  // 从卡片内文本/图片 URL 里猜房源编号（猜不到返回 null）
  function guessCodeFromCard(card) {
    const html = card.innerHTML || '';
    const m = html.match(/housedelCode[=\-:]?\s*(\d{8,})/i)
      || html.match(/\/ershoufang\/(\d{8,})\.html/)
      || html.match(/\/(\d{9,})(?:\.|_|\/)/);
    if (m) return m[1];
    return null;
  }

  // ==========================================================================
  // 地图找房页：复选框注入
  // ==========================================================================
  function injectMapCheckboxes() {
    const cards = findMapCards();
    if (!cards.length) return false;
    let injected = 0;
    cards.forEach((c) => {
      const card = c.el;
      if (card.querySelector('.' + CB_CARD_CLS)) return;   // 已注入
      const info = parseMapCardFields(card, c.code);
      // 无编号时用临时 key 兜底：勾选、计数、标签都能用；
      // 只在「生成批量分享码」前必须补齐真实编号（那里会提示）。
      if (!info.code) info.code = c.code;   // 形如 map-0

      // 定位插入位置：优先放在户型图左侧；找不到就放在卡片最前面
      let anchor = card.querySelector('img');
      const holder = document.createElement('div');
      holder.className = CB_CARD_CLS;
      holder.style.cssText = 'position:absolute;left:6px;top:6px;z-index:20;'
        + 'width:16px;height:16px;line-height:16px;text-align:center;'
        + 'background:rgba(255,255,255,.94);border-radius:3px;'
        + 'box-shadow:0 1px 4px rgba(0,0,0,.22);cursor:pointer';

      const cb = document.createElement('input');
      cb.type = 'checkbox';
      cb.dataset.houseCode = info.code;
      cb.title = info.community + ' ' + info.price;
      cb.style.cssText = 'cursor:pointer;width:15px;height:15px;margin:0;padding:0;vertical-align:middle;display:block;margin:0 auto';
      if (STATE.checkedMap.has(info.code)) cb.checked = true;
      cb.addEventListener('change', () => {
        if (cb.checked) {
          STATE.checkedMap.set(info.code, info);
        } else {
          STATE.checkedMap.delete(info.code);
        }
        updateToolbarBadge();
      });
      cb.addEventListener('click', (e) => e.stopPropagation());
      holder.appendChild(cb);

      // 卡片本身需要 relative 定位，绝对定位的复选框才能贴合
      const pos = getComputedStyle(card).position;
      if (!pos || pos === 'static') card.style.position = 'relative';

      // 插到图片之前，让复选框压在图片左上角
      if (anchor && anchor.parentElement) {
        anchor.parentElement.insertBefore(holder, anchor);
      } else {
        card.insertBefore(holder, card.firstChild);
      }
      injected++;
    });
    return injected > 0;
  }

  // 地图找房页：全选当前可见的房源
  function selectAllMapCards(checked) {
    const cards = findMapCards();
    cards.forEach((c) => {
      const cb = c.el.querySelector('.' + CB_CARD_CLS + ' input');
      if (!cb) return;
      cb.checked = checked;
      cb.dispatchEvent(new Event('change', { bubbles: false }));
    });
  }

  // 同步地图卡片上的勾选状态（重渲染后恢复）
  function syncMapCheckedStates() {
    document.querySelectorAll('.' + CB_CARD_CLS + ' input').forEach(cb => {
      cb.checked = STATE.checkedMap.has(cb.dataset.houseCode);
    });
  }

  function injectCheckboxColumn() {
    const rows = document.querySelectorAll(SEL.tableRow);
    if (!rows.length) return false;
    // colgroup 最前插一根窄 col，否则复选框列会吃掉原第一列的 120px
    document.querySelectorAll('table').forEach((table) => {
      const cg = table.querySelector('colgroup');
      if (!cg || cg.querySelector('col.lbs-cb-col')) return;
      const col = document.createElement('col');
      col.className = 'lbs-cb-col';
      col.style.width = '26px';
      cg.insertBefore(col, cg.firstChild);
    });
    const header = rows[0];
    if (header.querySelector('th') && !header.querySelector('.' + CB_TH_CLS)) {
      const th = document.createElement('th');
      th.className = CB_TH_CLS;
      th.style.cssText = 'width:26px!important;min-width:26px!important;max-width:26px!important;padding:0 1px!important;text-align:center';
      const all = document.createElement('input');
      all.type = 'checkbox';
      all.title = '全选本页';
      all.style.cssText = 'cursor:pointer;width:15px;height:15px;margin:0;padding:0;vertical-align:middle';
      all.addEventListener('change', () => {
        document.querySelectorAll('.' + CB_TD_CLS + ' input').forEach(cb => {
          cb.checked = all.checked;
          cb.dispatchEvent(new Event('change', { bubbles: false }));
        });
        updateToolbarBadge();
      });
      th.appendChild(all);
      header.insertBefore(th, header.firstChild);
    }
    let injected = 0;
    for (const tr of rows) {
      if (tr.querySelector('th') || tr.querySelector('.' + CB_TD_CLS)) continue;
      const info = extractRowInfo(tr);
      if (!info) continue;
      const td = document.createElement('td');
      td.className = CB_TD_CLS;
      td.style.cssText = 'width:26px!important;min-width:26px!important;max-width:26px!important;padding:0 1px!important;text-align:center;vertical-align:middle;line-height:1';
      const cb = document.createElement('input');
      cb.type = 'checkbox';
      cb.dataset.houseCode = info.code;
      cb.title = info.community + ' ' + info.price;
      cb.style.cssText = 'cursor:pointer;width:15px;height:15px;margin:0;padding:0;vertical-align:middle;display:block;margin:0 auto';
      if (STATE.checkedMap.has(info.code)) cb.checked = true;
      cb.addEventListener('change', () => {
        if (cb.checked) {
          STATE.checkedMap.set(info.code, info);
        } else {
          STATE.checkedMap.delete(info.code);
        }
        updateToolbarBadge();
      });
      td.appendChild(cb);
      tr.insertBefore(td, tr.firstChild);
      injected++;
    }
    return injected > 0;
  }

  function syncCheckedStates() {
    // 翻页/重渲染后，按 checkedMap 恢复勾选，并回收失效页签
    document.querySelectorAll('.' + CB_TD_CLS + ' input').forEach(cb => {
      const code = cb.dataset.houseCode;
      cb.checked = STATE.checkedMap.has(code);
    });
    // 地图找房页的卡片复选框同样要恢复
    syncMapCheckedStates();
  }

  // ==========================================================================
  // 批量加关注 / 取消关注（直接调用真实接口，4 并发，无浮窗）
  // 关注：POST https://house.link.lianjia.com/feed/addFollow
  //       Content-Type: application/x-www-form-urlencoded
  //       bizId=<housedelCode>&bizType=10&followId=<ucid>&originId=90
  // 取消：POST https://house.link.lianjia.com/feed/cancelAttention
  //       Content-Type: application/x-www-form-urlencoded
  //       agentId=<ucid>&houseDelId=<housedelCode>
  // 本地记录：
  //   · lbs-follow-open-state = { followed:[...], unfollowed:[...] } 打开时状态
  //   · lbs-follow-list = 本次新关注的编号，供「取消刚才的关注」批量取消
  // ==========================================================================
  const FOLLOW_KEY = 'lbs-follow-list';
  const OPEN_STATE_KEY = 'lbs-follow-open-state';
  const ADD_FOLLOW_URL = 'https://house.link.lianjia.com/feed/addFollow';
  const CANCEL_FOLLOW_URL = 'https://house.link.lianjia.com/feed/cancelAttention';

  function sleep(ms) { return new Promise(r => setTimeout(r, ms)); }
  function getCookie(name) {
    const m = document.cookie.match(new RegExp('(?:^|;\\s*)' + name + '=([^;]*)'));
    return m ? decodeURIComponent(m[1]) : '';
  }
  function getAgentUcid() {
    let ucid = getCookie('login_ucid');
    if (!ucid) {
      const m = (getCookie('_lianjia_link_snid') || '').match(/^(\d+):/);
      if (m) ucid = m[1];
    }
    return ucid;
  }
  function getFollowList() {
    try { return JSON.parse(localStorage.getItem(FOLLOW_KEY) || '[]'); }
    catch (e) { return []; }
  }
  function saveFollowList(list) {
    try { localStorage.setItem(FOLLOW_KEY, JSON.stringify(list)); } catch (e) { /* 忽略 */ }
  }
  function getOpenState() {
    try {
      const o = JSON.parse(localStorage.getItem(OPEN_STATE_KEY) || '{}');
      return {
        followed: Array.isArray(o.followed) ? o.followed : [],
        unfollowed: Array.isArray(o.unfollowed) ? o.unfollowed : []
      };
    } catch (e) { return { followed: [], unfollowed: [] }; }
  }
  function saveOpenState(code, wasFollowing) {
    const o = getOpenState();
    const grp = wasFollowing ? 'followed' : 'unfollowed';
    const other = wasFollowing ? 'unfollowed' : 'followed';
    o[other] = o[other].filter(c => c !== code);
    if (o[grp].indexOf(code) < 0) o[grp].push(code);
    try { localStorage.setItem(OPEN_STATE_KEY, JSON.stringify(o)); } catch (e) { /* 忽略 */ }
  }
  function getKnownOpenState(code) {
    const o = getOpenState();
    if (o.followed.indexOf(code) >= 0) return true;
    if (o.unfollowed.indexOf(code) >= 0) return false;
    return null;
  }

  async function postFollow(url, body) {
    const ucid = getAgentUcid();
    const headers = {
      'Content-Type': 'application/x-www-form-urlencoded',
      'accept': 'application/json',
      'X-Requested-With': 'XMLHttpRequest'
    };
    if (ucid) headers['lianjia_bucid'] = ucid;
    const r = await fetch(url, {
      method: 'POST', headers: headers, body: body, credentials: 'include'
    });
    let j = null;
    try { j = await r.json(); } catch (e) { /* 非 JSON 响应按状态码判断 */ }
    if (!r.ok) throw new Error('HTTP ' + r.status);
    if (j && (j.success === false || j.ok === false)) {
      throw new Error(j.message || j.msg || j.error_msg || '接口返回失败');
    }
    // 链家返回 message 为「帮手，操作成功」，code/status 可能是字符串状态而非数字错误码
    // 只有数字型非零 code/status 且文案不含「成功」时才判失败
    const msg = j ? String(j.message || j.msg || j.error_msg || '') : '';
    const numOf = v => (v != null && v !== '' && !isNaN(Number(v))) ? Number(v) : null;
    const c = j ? numOf(j.code) : null, st = j ? numOf(j.status) : null;
    if (!/成功|success|ok/i.test(msg)
      && ((c != null && c !== 0 && c !== 200) || (st != null && st !== 0 && st !== 200))) {
      throw new Error(msg || ('code=' + (c != null ? c : j.code) + ' status=' + (st != null ? st : j.status)));
    }
    return true;
  }
  function followOne(code) {
    const ucid = getAgentUcid();
    return postFollow(ADD_FOLLOW_URL,
      'bizId=' + encodeURIComponent(code) + '&bizType=10&followId=' + encodeURIComponent(ucid) + '&originId=90');
  }
  function cancelOne(code) {
    const ucid = getAgentUcid();
    return postFollow(CANCEL_FOLLOW_URL,
      'agentId=' + encodeURIComponent(ucid) + '&houseDelId=' + encodeURIComponent(code));
  }

  // 批量加关注：已关注直接跳过并记录，未关注/未知直接并发调接口
  async function onFollowChecked() {
    if (STATE.busy) { toast('正在处理，请稍候'); return; }
    const codes = [...STATE.checkedMap.keys()].filter(c => /^\d{8,}$/.test(c));
    if (!codes.length) { toast('请先勾选房源（无编号的地图卡片无法加关注）'); return; }
    const ucid = getAgentUcid();
    if (!ucid) { toast('未取到登录经纪人 ucid（login_ucid），请刷新页面后重试'); return; }
    STATE.busy = true;
    const record = new Set(getFollowList());
    let ok = 0, skipped = 0;
    const failed = [], jobs = [];
    for (const code of codes) {
      if (getKnownOpenState(code) === true) { skipped++; continue; }
      jobs.push(code);
    }
    try {
      const results = await poolLimit(jobs.map(code => () => followOne(code)), 4);
      results.forEach((r, i) => {
        if (r.ok) { ok++; saveOpenState(jobs[i], false); record.add(jobs[i]); }
        else failed.push(jobs[i] + '(' + (r.e && r.e.message || r.e) + ')');
      });
    } finally {
      saveFollowList([...record]);
      STATE.busy = false;
    }
    toast('已关注 ' + ok + ' 套（接口并发）'
      + (skipped ? '，' + skipped + ' 套原本已关注已跳过' : '')
      + (failed.length ? '；' + failed.length + ' 套未成功：' + failed.join(',') : ''));
    if (ok) updateToolbarBadge();
  }

  // 一键取消刚才（本地记录里）的关注：逐套带自己的 houseDelId，4 并发
  async function onUnfollowChecked() {
    if (STATE.busy) { toast('正在处理，请稍候'); return; }
    const list = getFollowList();
    if (!list.length) { toast('没有已记录的关注'); return; }
    const ucid = getAgentUcid();
    if (!ucid) { toast('未取到登录经纪人 ucid（login_ucid），请刷新页面后重试'); return; }
    STATE.busy = true;
    let ok = 0;
    const failed = [];
    try {
      const results = await poolLimit(list.map(code => () => cancelOne(code)), 4);
      results.forEach((r, i) => {
        if (r.ok) ok++;
        else failed.push(list[i] + '(' + (r.e && r.e.message || r.e) + ')');
      });
    } finally {
      saveFollowList([]);   // 无论成功与否清空记录，下次操作从干净状态开始
      STATE.busy = false;
    }
    toast('已取消关注 ' + ok + ' 套'
      + (failed.length ? '；' + failed.length + ' 套未成功：' + failed.join(',') : '')
      + '。记录已清空');
  }

  // ---------- 悬浮工具栏（圆球 + 悬停/拖拽展开面板） ----------
  function injectToolbarStyle() {
    if (document.getElementById('lbs-toolbar-style')) return;
    const st = document.createElement('style');
    st.id = 'lbs-toolbar-style';
    st.textContent = [
      '#lbs-toolbar{position:fixed;right:24px;bottom:96px;z-index:99990;font-size:13px;color:#303133;font-family:inherit;user-select:none;-webkit-user-select:none}',
      '#lbs-toolbar .lbs-ball{',
      '  width:60px;height:60px;border-radius:50%;box-sizing:border-box;',
      '  background:linear-gradient(145deg,#3b93ff,#1f6fd6);color:#fff;',
      '  display:flex;flex-direction:column;align-items:center;justify-content:center;gap:1px;',
      '  font-size:12px;font-weight:600;line-height:1.25;letter-spacing:.5px;position:relative;',
      '  cursor:grab;box-shadow:0 6px 20px rgba(31,111,214,.36);',
      '  border:2px solid rgba(255,255,255,.9);transition:transform .16s,box-shadow .16s',
      '}',
      '#lbs-toolbar .lbs-ball:hover{transform:scale(1.06);box-shadow:0 8px 24px rgba(31,111,214,.5)}',
      '#lbs-toolbar .lbs-badge{',
      '  position:absolute;top:-3px;right:-3px;min-width:19px;height:19px;padding:0 5px;',
      '  border-radius:10px;background:#f56c6c;color:#fff;font-size:11px;font-weight:600;',
      '  display:flex;align-items:center;justify-content:center;box-shadow:0 1px 4px rgba(0,0,0,.2)',
      '}',
      '#lbs-toolbar .lbs-badge.lbs-zero{display:none}',
      '#lbs-toolbar .lbs-panel{',
      '  background:#fff;border:1px solid #ebeef5;border-radius:12px;',
      '  box-shadow:0 10px 32px rgba(31,45,61,.16);padding:10px;',
      '  width:276px;box-sizing:border-box;display:none;flex-direction:column;gap:2px;',
      '  position:absolute;cursor:default;overflow:hidden',
      '}',
      '#lbs-toolbar .lbs-head{',
      '  display:flex;align-items:center;justify-content:space-between;',
      '  padding:3px 6px 9px;margin-bottom:4px;border-bottom:1px solid #f0f2f5',
      '}',
      '#lbs-toolbar .lbs-head-title{font-size:12px;font-weight:600;color:#303133;letter-spacing:.3px}',
      '#lbs-toolbar .lbs-count{font-size:11px;color:#1f6fd6;background:#eef5ff;border-radius:10px;padding:2px 8px;font-weight:600}',
      '#lbs-toolbar .lbs-act{',
      '  display:flex;align-items:center;gap:8px;width:100%;height:36px;padding:0 10px;',
      '  border:1px solid transparent;border-radius:8px;background:transparent;',
      '  font-family:inherit;font-size:13px;font-weight:500;line-height:1;',
      '  white-space:nowrap;cursor:pointer;text-align:left;transition:background .14s,border-color .14s,transform .08s',
      '}',
      '#lbs-toolbar .lbs-act:active{transform:scale(.985)}',
      '#lbs-toolbar .lbs-ico{width:16px;height:16px;flex:0 0 16px;display:flex;align-items:center;justify-content:center}',
      '#lbs-toolbar .lbs-ico svg{width:15px;height:15px;display:block;fill:none;stroke:currentColor;stroke-width:1.8;stroke-linecap:round;stroke-linejoin:round}',
      '#lbs-toolbar .lbs-lbl{flex:0 0 auto}',
      '#lbs-toolbar .lbs-sub{margin-left:auto;font-size:11px;font-weight:400;opacity:.72}',
      '#lbs-toolbar .lbs-primary{background:linear-gradient(135deg,#3b93ff,#2474d9);color:#fff;box-shadow:0 2px 8px rgba(36,116,217,.22)}',
      '#lbs-toolbar .lbs-primary:hover{background:linear-gradient(135deg,#4b9eff,#2e7de6)}',
      '#lbs-toolbar .lbs-follow{background:linear-gradient(135deg,#00b876,#009963);color:#fff;box-shadow:0 2px 8px rgba(0,153,99,.22)}',
      '#lbs-toolbar .lbs-follow:hover{background:linear-gradient(135deg,#06c681,#00a76c)}',
      '#lbs-toolbar .lbs-soft{background:#f5f8fc;color:#334155;border-color:#e8eef6}',
      '#lbs-toolbar .lbs-soft:hover{background:#eaf2fc;color:#1f6fd6;border-color:#d6e6fb}',
      '#lbs-toolbar .lbs-ghost{color:#606266}',
      '#lbs-toolbar .lbs-ghost:hover{background:#f5f7fa;color:#303133}',
      '#lbs-toolbar .lbs-foot{border-top:1px solid #f0f2f5;margin-top:5px;padding-top:5px}',
      '#lbs-toolbar .lbs-clear{justify-content:center;height:32px;font-size:12px;color:#f56c6c;font-weight:500}',
      '#lbs-toolbar .lbs-clear:hover{background:#fef0f0}'
    ].join('\n');
    document.head.appendChild(st);
  }

  function renderToolbar() {
    if (document.getElementById('lbs-toolbar')) return;
    injectToolbarStyle();

    // 圆球状态和位置记忆（位置存在浏览器本地，刷新后仍在）
    const POS_KEY = 'lbs-toolbar-pos';
    const isTouch = window.matchMedia && window.matchMedia('(hover: none)').matches;
    let open = false;          // 面板是否展开
    let hideTimer = null;      // 鼠标移开后的收起延时（避免误触）
    let drag = null;           // 拖拽状态
    let suppressClick = false; // 拖拽刚结束时抑制一次点击

    const wrap = document.createElement('div');
    wrap.id = 'lbs-toolbar';

    // 圆球：默认只显示一个「批量 分享」小圆球，右上角带已选数量角标
    const ball = document.createElement('div');
    ball.id = 'lbs-ball';
    ball.className = 'lbs-ball';
    ball.innerHTML = '<span>批量</span><span>分享</span><span id="lbs-ball-badge" class="lbs-badge lbs-zero">0</span>';

    const ICO = {
      qr: '<svg viewBox="0 0 24 24"><rect x="3" y="3" width="7" height="7" rx="1"/><rect x="14" y="3" width="7" height="7" rx="1"/><rect x="3" y="14" width="7" height="7" rx="1"/><path d="M14 14h3v3h-3zM19 14h2M14 19h2M19 19h2M14 21h2"/></svg>',
      table: '<svg viewBox="0 0 24 24"><rect x="3" y="4" width="18" height="16" rx="2"/><path d="M3 10h18M3 15h18M9 4v16"/></svg>',
      star: '<svg viewBox="0 0 24 24"><path d="M12 3l2.7 5.5 6.1.9-4.4 4.3 1 6.1L12 17l-5.4 2.8 1-6.1L3.2 9.4l6.1-.9z"/></svg>',
      undo: '<svg viewBox="0 0 24 24"><path d="M9 14L4 9l5-5"/><path d="M4 9h10a6 6 0 0 1 0 12h-3"/></svg>'
    };
    const bar = document.createElement('div');
    bar.className = 'lbs-panel';
    const head = document.createElement('div');
    head.className = 'lbs-head';
    head.innerHTML = '<span class="lbs-head-title">房源工具</span>'
      + '<button type="button" class="lbs-usage-btn" title="使用说明（悬停查看、点击固定）">?</button>'
      + '<span id="lbs-count" class="lbs-count">已选 0 套</span>'
      + '<span class="lbs-meta">' + uEsc(metaLine()) + '</span>';
    bindUsageBtn(head.querySelector('.lbs-usage-btn'));
    bar.appendChild(head);

    const mkBtn = (icon, text, sub, cls, onClick) => {
      const b = document.createElement('button');
      b.type = 'button';
      b.className = 'lbs-act ' + cls;
      b.innerHTML = '<span class="lbs-ico">' + icon + '</span>'
        + '<span class="lbs-lbl">' + text + '</span>'
        + (sub ? '<span class="lbs-sub">' + sub + '</span>' : '');
      b.addEventListener('click', onClick);
      return b;
    };
    bar.appendChild(mkBtn(ICO.qr, '生成批量分享码', 'Link 扫码', 'lbs-primary', onFlintQr));
    bar.appendChild(mkBtn(ICO.table, '导出对比表', 'Excel', 'lbs-soft', onExportExcel));
    bar.appendChild(mkBtn(ICO.star, '加关注', '选中房源', 'lbs-follow', onFollowChecked));
    bar.appendChild(mkBtn(ICO.undo, '取消刚才的关注', '', 'lbs-ghost', onUnfollowChecked));
    const foot = document.createElement('div');
    foot.className = 'lbs-foot';
    const clearBtn = document.createElement('button');
    clearBtn.type = 'button';
    clearBtn.className = 'lbs-act lbs-clear';
    clearBtn.textContent = '清空已选';
    clearBtn.addEventListener('click', () => { clearChecked(); toast('已清空勾选'); });
    foot.appendChild(clearBtn);
    bar.appendChild(foot);

    wrap.appendChild(bar);
    wrap.appendChild(ball);

    // 面板定位：优先贴在圆球上方；空间不足时改放下方 / 左侧，避免超出屏幕
    function placePanel() {
      const b = ball.getBoundingClientRect();
      const WR = wrap.getBoundingClientRect();
      bar.style.left = '0px';
      bar.style.top = '0px';
      const pw = bar.offsetWidth, ph = bar.offsetHeight;
      const vw = window.innerWidth, vh = window.innerHeight;
      let left = b.left + b.width / 2 - pw / 2;
      let top = b.top - ph - 10;
      if (top < 8) top = b.bottom + 10;
      if (top + ph > vh - 8) top = Math.max(8, vh - ph - 8);
      left = Math.max(8, Math.min(left, vw - pw - 8));
      // 若面板与圆球重叠（比如圆球被拖到页面底部），放到圆球左边
      if (top < b.bottom && top + ph > b.top && left < b.right && left + pw > b.left) {
        left = Math.max(8, b.left - pw - 10);
      }
      // bar 是 wrap 的绝对定位子元素，转换成相对 wrap 的坐标
      bar.style.left = Math.round(left - WR.left) + 'px';
      bar.style.top = Math.round(top - WR.top) + 'px';
    }

    function showPanel() {
      if (open) return;
      clearTimeout(hideTimer);
      open = true;
      bar.style.display = 'flex';
      placePanel();
    }
    function hidePanel() {
      if (!open) return;
      open = false;
      bar.style.display = 'none';
    }

    // 鼠标悬停展开；触屏设备改为点击圆球展开/收起
    if (!isTouch) {
      wrap.addEventListener('mouseenter', () => {
        // 圆球与面板之间有间隙，鼠标移过去时会短暂离开 wrap 并启动收起计时；
        // 重新进入面板时必须取消它，否则面板会在鼠标已经移上去后消失。
        clearTimeout(hideTimer);
        if (!drag) showPanel();
      });
      wrap.addEventListener('mouseleave', () => {
        clearTimeout(hideTimer);
        hideTimer = setTimeout(() => { if (!drag) hidePanel(); }, 900);
      });
    }
    ball.addEventListener('click', (e) => {
      e.preventDefault();
      if (suppressClick) { suppressClick = false; return; }
      if (isTouch) { open ? hidePanel() : showPanel(); }
    });

    // 拖拽：按住圆球任意位置即可移动，松开后记住位置
    ball.addEventListener('mousedown', (e) => {
      if (e.button !== 0) return;
      const rect = wrap.getBoundingClientRect();
      drag = {
        startX: e.clientX, startY: e.clientY,
        startR: window.innerWidth - rect.right, startB: window.innerHeight - rect.bottom,
        moved: false
      };
      ball.style.cursor = 'grabbing';
      e.preventDefault();
    });
    document.addEventListener('mousemove', (e) => {
      if (!drag) return;
      const dx = e.clientX - drag.startX, dy = e.clientY - drag.startY;
      if (!drag.moved && Math.abs(dx) + Math.abs(dy) < 4) return;
      drag.moved = true;
      clearTimeout(hideTimer);
      hidePanel();
      const w = wrap.offsetWidth, h = ball.offsetHeight;
      const right = Math.max(0, Math.min(window.innerWidth - w, drag.startR - dx));
      const bottom = Math.max(0, Math.min(window.innerHeight - h, drag.startB - dy));
      wrap.style.right = right + 'px';
      wrap.style.bottom = bottom + 'px';
    });
    document.addEventListener('mouseup', () => {
      if (!drag) return;
      const moved = drag.moved;
      drag = null;
      ball.style.cursor = 'grab';
      if (moved) {
        // 存的是圆球右下角距窗口右边/下边的距离，与 wrap 的定位方式一致
        const rect = ball.getBoundingClientRect();
        try {
          localStorage.setItem(POS_KEY, JSON.stringify({
            right: Math.round(window.innerWidth - rect.right),
            bottom: Math.round(window.innerHeight - rect.bottom)
          }));
        } catch (err) { /* 隐私模式下忽略 */ }
        suppressClick = true;
        setTimeout(() => { suppressClick = false; }, 50);
      }
    });

    // 恢复上次拖到的位置
    try {
      const saved = JSON.parse(localStorage.getItem(POS_KEY) || 'null');
      if (saved && isFinite(saved.right) && isFinite(saved.bottom)) {
        wrap.style.right = Math.max(0, saved.right) + 'px';
        wrap.style.bottom = Math.max(0, saved.bottom) + 'px';
      }
    } catch (err) { /* 忽略坏数据 */ }

    document.body.appendChild(wrap);
    updateToolbarBadge();
  }

  function updateToolbarBadge() {
    const n = STATE.checkedMap.size;
    const el = document.getElementById('lbs-count');
    if (el) el.textContent = '已选 ' + n + ' 套';
    const badge = document.getElementById('lbs-ball-badge');
    if (badge) {
      badge.textContent = n > 99 ? '99+' : String(n);
      badge.classList.toggle('lbs-zero', n === 0);
    }
  }

  // 清空所有勾选（含翻页保留的），让下一批从零开始
  function clearChecked() {
    STATE.checkedMap.clear();
    document.querySelectorAll('.' + CB_TD_CLS + ' input').forEach(cb => { cb.checked = false; });
    document.querySelectorAll('.' + CB_CARD_CLS + ' input').forEach(cb => { cb.checked = false; });
    const all = document.querySelectorAll('.' + CB_TH_CLS + ' input')[0];
    if (all) all.checked = false;
    updateToolbarBadge();
  }

  // ---------- 火石批量分享码（Link APP 扫码 → 多套房源带看报告批量分享） ----------
  // 机制：拼出火石物料页 URL，在隐藏 iframe 内模拟点击「分享至手机」，取回官方二维码。
  const FLINT_ORIGIN = 'https://flint.lianjia.com';

  // 跨域请求：flint.lianjia.com 与列表页不同域，用 GM_xmlhttpRequest 走用户脚本通道
  function gmGet(url) {
    return new Promise((resolve, reject) => {
      if (typeof GM_xmlhttpRequest !== 'function') {
        reject(new Error('当前环境不支持跨域请求'));
        return;
      }
      GM_xmlhttpRequest({
        method: 'GET',
        url: url,
        anonymous: false,
        onload: function (res) {
          let j = null;
          try { j = JSON.parse(res.responseText); } catch (e) { j = null; }
          if (res.status >= 200 && res.status < 300) resolve(j);
          else reject(new Error((j && j.error_msg) || ('HTTP ' + res.status)));
        },
        onerror: function (res) { reject(new Error('网络请求失败：' + (res && res.status || 'error'))); },
        ontimeout: function () { reject(new Error('请求超时')); },
        timeout: 20000,
      });
    });
  }
  // 跨域 GET 一个 JSON 接口（flint.lianjia.com 与列表页不同域）
  async function flintGet(path) {
    const url = FLINT_ORIGIN + path;
    try {
      return await gmGet(url);
    } catch (e) {
      const r = await fetch(url, { credentials: 'include' });
      return await r.json();
    }
  }
  // 列表页 DOM 里没有小区 ID 与房间数，用火石批量接口一次补齐（供生成物料页 URL）
  async function enrichHouseMeta(codes) {
    try {
      const j = await flintGet('/flint/houselist?houseCodes=' + encodeURIComponent(codes.join(',')));
      const list = j && j.data;
      if (Array.isArray(list)) {
        for (const it of list) {
          const info = STATE.checkedMap.get(String(it && it.houseCode || ''));
          if (!info) continue;
          if (it.resblockId != null) info.communityId = String(it.resblockId);
          if (it.roomCnt) info.rooms = it.roomCnt;
          if (it.resblockName && !info.community) info.community = it.resblockName;
        }
      }
    } catch (e) {
      toast('获取房源小区信息失败：' + (e && e.message || e));
    }
  }
  // 展示二维码弹窗（官方生成的 base64 PNG）
  function showQrModal(img, title, flintUrl) {
    const old = document.getElementById('lbs-qr-modal');
    if (old) old.remove();
    const mask = document.createElement('div');
    mask.id = 'lbs-qr-modal';
    Object.assign(mask.style, {
      position: 'fixed', inset: '0', background: 'rgba(0,0,0,.5)',
      zIndex: 99996, display: 'flex', alignItems: 'center', justifyContent: 'center',
      fontFamily: 'inherit'
    });
    const box = document.createElement('div');
    Object.assign(box.style, {
      background: '#fff', borderRadius: '12px', padding: '28px 32px',
      display: 'flex', flexDirection: 'column', alignItems: 'center', gap: '14px',
      boxShadow: '0 12px 48px rgba(0,0,0,.3)'
    });
    const t = document.createElement('strong');
    t.textContent = title;
    t.style.cssText = 'font-size:16px;color:#303133';
    box.appendChild(t);

    const imgEl = document.createElement('img');
    imgEl.src = img;
    imgEl.style.cssText = 'width:260px;height:260px;border:1px solid #ebeef5;border-radius:8px;display:block';
    box.appendChild(imgEl);

    const hint = document.createElement('div');
    hint.textContent = '使用 Link APP「扫一扫」识别，即可打开多套房源的带看报告并自行分享';
    hint.style.cssText = 'font-size:12px;color:#909399';
    box.appendChild(hint);
    const hint2 = document.createElement('div');
    hint2.textContent = '支持 Link、A+ 扫描';
    hint2.style.cssText = 'font-size:12px;color:#909399';
    box.appendChild(hint2);
    if (flintUrl) {
      const linkBox = document.createElement('div');
      linkBox.style.cssText = 'max-width:520px;word-break:break-all;font-size:11px;color:#909399;background:#fafbfc;border:1px dashed #dcdfe6;border-radius:6px;padding:8px 10px;text-align:left';
      linkBox.textContent = '火石物料页：' + flintUrl;
      box.appendChild(linkBox);
    }
    const foot = document.createElement('div');
    foot.style.cssText = 'display:flex;gap:10px';
    const mkB = (txt, bg, fn) => {
      const b = document.createElement('button');
      b.textContent = txt;
      b.style.cssText = 'border:0;border-radius:6px;padding:6px 14px;cursor:pointer;font-size:13px;color:#fff;background:' + bg;
      b.addEventListener('click', fn);
      return b;
    };
    foot.appendChild(mkB('下载二维码', '#67c23a', () => {
      const name = '批量分享码_' + new Date().toISOString().slice(0, 10).replace(/-/g, '') + '.png';
      const a = document.createElement('a');
      a.href = img;
      a.download = name;
      document.body.appendChild(a);
      a.click();
      a.remove();
    }));
    if (flintUrl) {
      foot.appendChild(mkB('打开火石物料页', '#e6a23c', () => {
        window.open(flintUrl, '_blank', 'noopener');
      }));
    }
    foot.appendChild(mkB('清除已选', '#f56c6c', () => { clearChecked(); mask.remove(); }));
    foot.appendChild(mkB('关闭', '#909399', () => mask.remove()));
    box.appendChild(foot);
    mask.appendChild(box);
    mask.addEventListener('click', e => { if (e.target === mask) mask.remove(); });
    document.body.appendChild(mask);
  }

  // 火石物料页直达链接（houseData + communityIds + roomIds），作为跨域失败时的兜底
  // 注意：communityIds 不能为空，否则火石返回「接口请求错误」
  function buildFlintPageUrl(codes) {
    const infos = codes.map(c => STATE.checkedMap.get(c)).filter(Boolean);
    // 已知的小区 ID 列表
    let ids = infos.map(i => i.communityId || '');
    // 全部为空时（接口未取到），若能查到任意一套的有效值就整体复用，保证非空
    if (ids.every(x => !x)) {
      const known = ids.find(Boolean);
      if (known) ids = ids.map(() => known);
    }
    // 仍有个别为空时，用第一个有效值兜底填充，避免出现 ",,," 这种空位
    const firstValid = ids.find(Boolean);
    if (firstValid) ids = ids.map(x => x || firstValid);
    const communityIds = ids.join(',');
    const roomIds = infos.map(i => (i.rooms || 1)).join(',');
    // 逗号保持原样（服务端可正常解析），不做 URL 编码
    return FLINT_ORIGIN + '/houseInfo'
      + '?houseData=' + codes.join(',')
      + '&communityIds=' + communityIds
      + '&roomIds=' + roomIds;
  }
  async function onFlintQr() {
    if (STATE.busy) { toast('正在处理，请稍候'); return; }
    const codes = Array.from(STATE.checkedMap.keys());
    if (!codes.length) { toast('请先勾选房源'); return; }
    STATE.busy = true;
    toast('正在获取房源小区信息…');
    try {
      // 先补齐小区 ID 与房间数，否则火石链接拼不出来
      await enrichHouseMeta(codes);
      const missing = codes.filter(c => !(STATE.checkedMap.get(c) || {}).communityId);
      if (missing.length === codes.length) {
        // 一套都没取到小区 ID：火石链接必然报错，直接引导用户去火石物料页手动生成
        const fallback = 'http://flint.lianjia.com/houseInfo?houseData=' + codes.join(',');
        toast('未取到小区 ID，已打开火石物料页');
        window.open(fallback, '_blank', 'noopener');
        return;
      }
      if (missing.length) {
        toast('有 ' + missing.length + ' 套未取到小区 ID，将用同一小区兜底');
      }
      // 走火石官方链路：隐藏 iframe 打开火石物料页 → 模拟点击「分享至手机」→ 取回官方二维码
      const flintUrl = buildFlintPageUrl(codes);
      toast('正在火石生成批量分享码…');
      const res = await HOST.fetchOfficialQr(flintUrl, 90000);
      showQrModal(res.img, '批量分享码（' + codes.length + ' 套）', flintUrl);
      // 生成后保留勾选：用户可能还要接着导出表格或重新生成，
      // 需要重新开始时手动点「清空已选」即可。
      toast('已生成，Link 扫码即可分享');
    } catch (e) {
      const flintUrl = buildFlintPageUrl(codes);
      toast('自动生成失败：' + (e && e.message || e) + '，已打开火石物料页');
      window.open(flintUrl, '_blank', 'noopener');
    } finally {
      STATE.busy = false;
    }
  }

  // ---------- 导出对比表（真 xlsx，模板：小区/户型图/户型/面积/价格/单价/朝向/楼层/得房率/备注） ----------
  // 取数原则（用户确认）：所有数据直接取列表页勾选行，不调火石数据接口；
  // 唯一例外是户型图：列表页无户型图，用火石 /flint/houselist 只取图片 URL。
  // 自动填：小区/户型/面积/价格/单价(公式)/朝向/楼层(如「中/4」)；
  // 留空给用户手填：得房率、备注。
  function num(s) {
    const m = String(s || '').match(/[\d.]+/);
    return m ? parseFloat(m[0]) : null;
  }
  // 把远程图片转成 base64（供嵌入 xlsx）。
  // fixed=true 时统一重绘成 4:3 白底画布，保证所有户型图在表格里大小一致、不变形。
  async function fetchImageBase64(url, fixed) {
    if (!url) return null;
    try {
      const res = await fetch(url, { credentials: 'omit' });
      if (!res.ok) return null;
      const ct = res.headers.get('content-type') || 'image/jpeg';
      const blob = await res.blob();
      if (fixed) {
        const objUrl = URL.createObjectURL(blob);
        const im = await new Promise(resolve => {
          const img = new Image();
          img.onload = () => resolve(img);
          img.onerror = () => resolve(null);
          img.src = objUrl;
        });
        URL.revokeObjectURL(objUrl);
        if (!im || !im.naturalWidth || !im.naturalHeight) return null;
        const TW = 480, TH = 360; // 4:3
        const cv = document.createElement('canvas');
        cv.width = TW; cv.height = TH;
        const ctx = cv.getContext('2d');
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, TW, TH);
        const ratio = Math.min(TW / im.naturalWidth, TH / im.naturalHeight);
        const dw = Math.round(im.naturalWidth * ratio);
        const dh = Math.round(im.naturalHeight * ratio);
        ctx.drawImage(im, Math.round((TW - dw) / 2), Math.round((TH - dh) / 2), dw, dh);
        const b64 = cv.toDataURL('image/jpeg', 0.92).split(',')[1] || '';
        return b64 ? { b64: b64, ext: 'jpeg', w: TW, h: TH } : null;
      }
      const b64 = await new Promise(resolve => {
        const fr = new FileReader();
        fr.onload = () => resolve(String(fr.result).split(',')[1] || '');
        fr.onerror = () => resolve('');
        fr.readAsDataURL(blob);
      });
      if (!b64) return null;
      const ext = ct.indexOf('png') >= 0 ? 'png' : (ct.indexOf('gif') >= 0 ? 'gif' : 'jpeg');
      let w = 0, h = 0;
      try {
        const dim = await new Promise((resolve) => {
          const im = new Image();
          im.onload = () => resolve({ w: im.naturalWidth, h: im.naturalHeight });
          im.onerror = () => resolve(null);
          im.src = 'data:' + (ext === 'png' ? 'image/png' : 'image/jpeg') + ';base64,' + b64;
        });
        if (dim) { w = dim.w; h = dim.h; }
      } catch (e) { /* 尺寸取不到就按默认框 */ }
      return { b64: b64, ext: ext, w: w, h: h };
    } catch (e) { return null; }
  }
  async function onExportExcel() {
    if (STATE.busy) { toast('正在处理，请稍候'); return; }
    const codes = Array.from(STATE.checkedMap.keys());
    if (!codes.length) { toast('请先勾选房源'); return; }
    STATE.busy = true;
    toast('正在从列表页取数…');
    try {
      // 全部字段直接取列表页勾选行缓存（extractRowInfo 已抓好的数据）
      const rowsData = codes.map(code => {
        const info = STATE.checkedMap.get(code) || {};
        const areaNum = num(info.area);           // 建筑面积（列表页「45.88平」）
        const priceNum = num(info.price);         // 总价（列表页「630万」）
        return {
          code: code,
          社区: stripBizCircle(info.community || ''),  // 只留小区名，去掉板块
          户型: info.layout || '',
          面积: areaNum != null ? areaNum : '',
          价格万: priceNum != null ? priceNum : '',
          朝向: info.orientation || '',
          楼层: (info.floor || '').trim(),       // 列表页「中/4」格式，直接用
          coverImg: info.coverImg || '',          // 列表页首图（兜底用）
        };
      });

      // 户型图：逐套从火石 detail 接口取「这套房子自己的」户型图。
      // 不再用 houselist 批量结果——它对无户型图的房源可能带出别人的图。
      // 原则：有就放，没有就空着，绝不塞别的房源的图。
      toast('正在获取户型图…');
      const frameMap = {};
      await Promise.all(codes.map(async (code) => {
        try {
          const r = await flintGet('/flint/detail?houseData=' + encodeURIComponent(code));
          const d = r && r.data && (Array.isArray(r.data) ? r.data[0] : r.data);
          const url = d && d.frameImage ? String(d.frameImage) : '';
          if (url) frameMap[code] = url;
        } catch (e) { /* 单套失败按无户型图处理（留空） */ }
      }));

      // 图片统一重绘为 4:3 并嵌入，固定显示尺寸，不会撑爆行高
      // 没有户型图的房源直接留空（不用首图兜底），格子大小由统一行高保证
      toast('正在嵌入户型图…');
      const images = [];
      // 显示区域：4.4cm x 3.3cm（EMU：1cm = 360000）
      const MAX_CX = 1584000, MAX_CY = 1188000;
      for (const r of rowsData) {
        const url = frameMap[r.code] || '';   // 只用火石户型图，没有就留空
        if (!url) { r._img = -1; continue; }
        const img = await fetchImageBase64(url, true);
        if (!img) { r._img = -1; continue; }
        // 统一尺寸：图片已重绘为 4:3，这里固定 4.4cm × 3.3cm，所有格子整齐一致
        img.cx = MAX_CX; img.cy = MAX_CY;
        images.push(img);
        r._img = images.length - 1;
      }

      // 按模板列序组装：全部居中；单价列公式、两位小数数值格式
      const header = ['小区', '房源编号', '户型图', '户型', '面积', '价格/万', '单价/万', '朝向', '楼层', '备注'];
      const rows = [header.map(v => ({ v: v, s: 1 }))];
      const T = 4;   // 文本居中样式
      rowsData.forEach((r, i) => {
        const excelRow = i + 2;
        rows.push([
          { v: r.社区, s: T },
          { v: r.code, s: T },                                    // 房源编码，便于日后对照
          r._img >= 0 ? { img: r._img } : '',
          { v: r.户型, s: T },
          { v: r.面积, s: 5 },                                    // 面积：两位小数 + ㎡（仍是数字）
          { v: r.价格万, s: 6 },                                  // 价格：整数 + 万（仍是数字）
          { f: 'F' + excelRow + '/E' + excelRow, s: 7 },          // 单价：公式（价格列F / 面积列E），两位小数 + 万
          { v: r.朝向, s: T },
          { v: r.楼层, s: T },
          // 备注：留空手填
          { v: '', s: T },
        ]);
      });
      const sheets = [{
        name: '房源对比',
        cols: [{ w: 18 }, { w: 16 }, { w: 22 }, { w: 12 }, { w: 10 }, { w: 10 }, { w: 10 }, { w: 10 }, { w: 10 }, { w: 60 }],
        rows: rows,
        // 行高：表头一行，数据行按图片显示高度统一设置（Excel 行高单位 pt，1pt ≈ 0.035cm）
        rowHeights: (function () {
          const hs = [24];   // 表头
          // 固定按户型图显示框高度（4.4x3.3cm 里的 3.3cm）算行高，
          // 有图无图都一样，保证空格子与有图的格子大小一致
          const MAX_CY = 1188000;
          const dataPt = Math.max(30, Math.min(150, Math.ceil((MAX_CY / 360000) / 0.0353) + 6));
          for (let i = 0; i < rowsData.length; i++) hs.push(dataPt);
          return hs;
        })(),
      }];
      const res = MiniXLSX.build(sheets, images);
      const blob = new Blob([res.zip], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = '房源对比_' + new Date().toISOString().slice(0, 10).replace(/-/g, '') + '.xlsx';
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 8000);
      // 导出后保留勾选：需要重新开始时手动点「清空已选」
      toast('已导出 ' + rowsData.length + ' 套');
    } catch (e) {
      toast('导出失败：' + (e && e.message || e));
    } finally {
      STATE.busy = false;
    }
  }
  // ---------- 启动 ----------
  function init() {
    renderToolbar();
    // 地图找房页：左侧是 div 卡片列表，走另一套注入逻辑
    const isMapPage = /\/search\/sale\/mapSearch/i.test(location.pathname + location.search);
    const tryInject = throttle(() => {
      if (isMapPage) {
        injectMapCheckboxes();
      } else {
        injectCheckboxColumn();
      }
      syncCheckedStates();
    }, 400);
    tryInject();
    const mo = new MutationObserver(tryInject);
    mo.observe(document.body, { childList: true, subtree: true });
    console.log('[Link批量分享] 已启用' + (isMapPage ? '（地图找房模式）' : ''));

    // 地图页若迟迟识别不到房源，给一次提示（引导用「复制页面结构」排查）
    if (isMapPage) {
      setTimeout(() => {
        if (!document.querySelector('.' + CB_CARD_CLS + ' input')) {
          const hasAnyLink = findHouseLinks(document).length > 0;
          toast(hasAnyLink
            ? '未识别到房源卡片，点「复制页面结构」可反馈结构信息'
            : '本页未加载出房源，请先在地图上选中小区');
        }
      }, 4000);
    }
  }

  // ==========================================================================
  // 双端握手：列表页（父）↔ 火石物料页（iframe 内）
  //
  // 背景（实测）：
  //   · 火石「分享至手机」弹窗里的二维码是一张 <img src="data:image/png;base64,...">，
  //     解码内容为 https://huoshi.ke.com/app/daikanreport?daikanReport=Flint:SHARE:<hash>
  //   · 父页与 flint.lianjia.com 跨源，读取 iframe DOM 会被浏览器 SecurityError 拒绝，
  //     但 postMessage 是允许的。
  //   · 因此把「点击按钮、取回 base64」这一步放进 iframe 内部执行（此时同源可读 DOM），
  //     再把结果 postMessage 回列表页展示。
  // ==========================================================================
  const MSG_REQUEST = 'LBS_FLINT_QR_REQUEST';
  const MSG_RESULT = 'LBS_FLINT_QR_RESULT';

  // ---- 火石端（在 flint.lianjia.com 内运行，与父页同源，可自由操作 DOM） ----
  function flintAgentSide() {
    // 只在 iframe 内（被父页嵌入）才工作
    if (window.top === window.self) return;
    let done = false;
    let busy = false;   // 正在处理一次请求，避免重复点击打断二维码生成

    function postBack(ok, payload) {
      if (done) return;
      done = true;
      busy = false;
      try {
        window.parent.postMessage({ type: MSG_RESULT, ok: ok, payload: payload }, '*');
      } catch (e) { /* 忽略 */ }
    }

    function findShareBtn(doc) {
      return Array.from(doc.querySelectorAll('span.primary_btn, button, a'))
        .find(e => (e.textContent || '').trim() === '分享至手机');
    }

    // 等待火石页面把「分享至手机」按钮渲染出来（页面加载 + 勾选房源需要时间）
    function waitBtn(doc, tries) {
      if (tries <= 0) { postBack(false, { error: '火石页面未出现「分享至手机」按钮，请确认链接中的房源已勾选' }); return; }
      setTimeout(() => {
        let btn = null;
        try { btn = findShareBtn(doc); } catch (e) { /* 忽略 */ }
        if (!btn) { waitBtn(doc, tries - 1); return; }
        try {
          // 关闭上一次可能残留的弹窗
          const oldWrap = doc.querySelector('.ant-modal-wrap');
          const oldClose = oldWrap && oldWrap.querySelector('.ant-modal-close');
          if (oldClose) oldClose.click();
          btn.click();
          pollQr(doc, 40);
        } catch (err) {
          postBack(false, { error: String(err && err.message || err) });
        }
      }, 1000);
    }

    function pollQr(doc, tries) {
      if (tries <= 0) { postBack(false, { error: '未取到二维码图片，请确认火石页已勾选房源' }); return; }
      setTimeout(() => {
        try {
          const wrap = doc.querySelector('.ant-modal-wrap');
          const img = wrap && wrap.querySelector('.daikan-qrcode-modal img');
          if (img && img.src && img.src.indexOf('base64') > 0) {
            postBack(true, { img: img.src });
            return;
          }
        } catch (e) { /* 忽略 */ }
        pollQr(doc, tries - 1);
      }, 1000);
    }

    window.addEventListener('message', function (e) {
      let msg = null;
      try { msg = e.data; } catch (err) { return; }
      if (!msg || msg.type !== MSG_REQUEST) return;
      // 父页会周期性重发请求（防止代理端因页面重载丢失）。
      // 若正在处理中则忽略，否则重复点击会关掉刚弹出的窗口，导致二维码永远生成不出来。
      if (busy) return;
      busy = true;
      done = false;
      waitBtn(document, 60);
    });
    console.log('[Link批量分享] 火石端代理已就绪');
  }

  // ---- 列表页端（父页） ----
  function hostSide() {
    const FRAME_ID = 'lbs-flint-frame';

    function removeFrame() {
      const f = document.getElementById(FRAME_ID);
      if (f) f.remove();
    }

    // 在 iframe 内加载火石物料页
    function openFlintFrame(flintUrl) {
      removeFrame();
      const f = document.createElement('iframe');
      f.id = FRAME_ID;
      f.setAttribute('aria-hidden', 'true');
      Object.assign(f.style, {
        position: 'fixed', left: '0', top: '0', width: '1px', height: '1px',
        border: '0', opacity: '0.02', pointerEvents: 'none', zIndex: '1'
      });
      f.src = flintUrl;
      document.body.appendChild(f);
      return f;
    }

    let pending = null;   // { resolve, reject, timer }
    function cleanupPending() {
      if (pending && pending.timer) clearTimeout(pending.timer);
      pending = null;
    }

    window.addEventListener('message', function (e) {
      let msg = null;
      try { msg = e.data; } catch (err) { return; }
      if (!msg || msg.type !== MSG_RESULT) return;
      if (!pending) return;
      const p = pending;
      cleanupPending();
      removeFrame();
      if (msg.ok) p.resolve(msg.payload);
      else p.reject(new Error((msg.payload && msg.payload.error) || '火石端返回失败'));
    });

    /**
     * 在隐藏的 iframe 中打开火石物料页，点「分享至手机」，取回官方二维码（base64 PNG）
     */
    function fetchOfficialQr(flintUrl, timeoutMs) {
      return new Promise((resolve, reject) => {
        const f = openFlintFrame(flintUrl);
        let settled = false;
        const timer = setTimeout(() => {
          if (settled) return;
          settled = true;
          cleanupPending();
          removeFrame();
          reject(new Error('等待火石生成二维码超时（' + Math.round(timeoutMs / 1000) + ' 秒），请检查火石页面是否正常勾选了房源'));
        }, timeoutMs || 120000);

        pending = {
          timer: timer,
          resolve: (v) => { if (!settled) { settled = true; resolve(v); } },
          reject: (e) => { if (!settled) { settled = true; reject(e); } },
        };

        // 反复请求火石端代理执行：代理脚本可能晚于 iframe 加载就绪，或因页面重载被清掉。
        // 火石端对重复请求是幂等的（会先关闭残留弹窗再点一次）。
        const ask = () => {
          try {
            f.contentWindow.postMessage({ type: MSG_REQUEST }, '*');
          } catch (err) { /* 忽略 */ }
        };
        let n = 0;
        const t = setInterval(() => {
          n++;
          ask();
          if (n > 100 || settled) clearInterval(t);
        }, 1200);
        f.addEventListener('load', () => { /* 首次 load 后由上面的定时器负责 */ });
      });
    }

    return { fetchOfficialQr: fetchOfficialQr };
  }

  // ---------- 入口分流 ----------
  if (location.hostname === 'flint.lianjia.com') {
    flintAgentSide();
    return;
  }
  const HOST = hostSide();

  init();
})();
