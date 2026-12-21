// ==UserScript==
// @name         房源批量分享给客户
// @version      8.0.1
// @description  房源列表页 / 地图找房页勾选多套后（地图页支持无链接卡片，多路探测）：在火石物料页内模拟点击「分享至手机」，取回官方生成的批量分享二维码（Link APP 扫码即分享多套房源，含实勘图）；另可勾选房源一键导出对比表（Excel，含户型图）
// @author       有你真好
// @match        https://house.link.lianjia.com/search/sale/*
// @match        https://house.link.lianjia.com/search/sale
// @match        https://house.link.lianjia.com/search/sale/mapSearch
// @match        https://flint.lianjia.com/*
// @run-at       document-idle
// @grant        GM_xmlhttpRequest
// @grant        GM_setClipboard
// @connect      image1.ljcdn.com
// @connect      flint.lianjia.com
// @connect      huoshi.ke.com
// @updateURL    https://cdn.jsdelivr.net/gh/m16yjq/script@main/房源批量分享给客户.user.js
// @downloadURL  https://cdn.jsdelivr.net/gh/m16yjq/script@main/房源批量分享给客户.user.js
// ==/UserScript==

(function () {
  'use strict';

  // ---------- 状态与常量 ----------
  const STATE = { busy: false, checkedMap: new Map() };
  // 二维码模式：'app' = Link APP 扫一扫（lianjialink:// 内网详情）；'wx' = 微信小程序码
  const QR_MODE = { current: 'app' };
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
    // 地图找房页的容器（左侧面板），用于限定搜索范围，避免误伤地图上的其它 DOM
    panel: '.map-search-list, .list-panel, [class*="mapSearch"] [class*="list"], [class*="map-list"], [class*="houseList"], [class*="panel"]',
    // 排序标签栏（最新 / 按总价 / 按面积 / 按居室 / 按评分）
    sortBar: '[class*="sort"], [class*="tab"], [class*="filter"]',
    sortKeywords: ['最新', '按总价', '按面积', '按居室', '按评分'],
    // 单价文本特征：xxx元/平
    unitPriceRe: /(\d[\d.]*)\s*元\s*\/\s*平/,
    // 总价文本特征：xxx万
    totalPriceRe: /(\d[\d.]*)\s*万/,
    // 户型文本特征：1-1-1-1 或 2室2厅
    // 户型必须成组出现，用「非数字」边界防止把面积数字吸进最后一组：
    // 例如相邻 span 拼成 "1-1-1-142.42㎡" 时，应解析成户型 1-1-1-1 + 面积 42.42
    layoutDashRe: /(?<![\d.])(\d{1,2})-(\d{1,2})-(\d{1,2})-(\d{1,2})(?![\d.])/,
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

  // ---------- QR 生成器（qrcode-generator 官方库 MIT） ----------
  //---------------------------------------------------------------------
//
// QR Code Generator for JavaScript
//
// Copyright (c) 2009 Kazuhiko Arase
//
// URL: http://www.d-project.com/
//
// Licensed under the MIT license:
//  http://www.opensource.org/licenses/mit-license.php
//
// The word 'QR Code' is registered trademark of
// DENSO WAVE INCORPORATED
//  http://www.denso-wave.com/qrcode/faqpatent-e.html
//
//---------------------------------------------------------------------

var qrcode = function() {

  //---------------------------------------------------------------------
  // qrcode
  //---------------------------------------------------------------------

  /**
   * qrcode
   * @param typeNumber 1 to 40
   * @param errorCorrectionLevel 'L','M','Q','H'
   */
  var qrcode = function(typeNumber, errorCorrectionLevel) {

    var PAD0 = 0xEC;
    var PAD1 = 0x11;

    var _typeNumber = typeNumber;
    var _errorCorrectionLevel = QRErrorCorrectionLevel[errorCorrectionLevel];
    var _modules = null;
    var _moduleCount = 0;
    var _dataCache = null;
    var _dataList = [];

    var _this = {};

    var makeImpl = function(test, maskPattern) {

      _moduleCount = _typeNumber * 4 + 17;
      _modules = function(moduleCount) {
        var modules = new Array(moduleCount);
        for (var row = 0; row < moduleCount; row += 1) {
          modules[row] = new Array(moduleCount);
          for (var col = 0; col < moduleCount; col += 1) {
            modules[row][col] = null;
          }
        }
        return modules;
      }(_moduleCount);

      setupPositionProbePattern(0, 0);
      setupPositionProbePattern(_moduleCount - 7, 0);
      setupPositionProbePattern(0, _moduleCount - 7);
      setupPositionAdjustPattern();
      setupTimingPattern();
      setupTypeInfo(test, maskPattern);

      if (_typeNumber >= 7) {
        setupTypeNumber(test);
      }

      if (_dataCache == null) {
        _dataCache = createData(_typeNumber, _errorCorrectionLevel, _dataList);
      }

      mapData(_dataCache, maskPattern);
    };

    var setupPositionProbePattern = function(row, col) {

      for (var r = -1; r <= 7; r += 1) {

        if (row + r <= -1 || _moduleCount <= row + r) continue;

        for (var c = -1; c <= 7; c += 1) {

          if (col + c <= -1 || _moduleCount <= col + c) continue;

          if ( (0 <= r && r <= 6 && (c == 0 || c == 6) )
              || (0 <= c && c <= 6 && (r == 0 || r == 6) )
              || (2 <= r && r <= 4 && 2 <= c && c <= 4) ) {
            _modules[row + r][col + c] = true;
          } else {
            _modules[row + r][col + c] = false;
          }
        }
      }
    };

    var getBestMaskPattern = function() {

      var minLostPoint = 0;
      var pattern = 0;

      for (var i = 0; i < 8; i += 1) {

        makeImpl(true, i);

        var lostPoint = QRUtil.getLostPoint(_this);

        if (i == 0 || minLostPoint > lostPoint) {
          minLostPoint = lostPoint;
          pattern = i;
        }
      }

      return pattern;
    };

    var setupTimingPattern = function() {

      for (var r = 8; r < _moduleCount - 8; r += 1) {
        if (_modules[r][6] != null) {
          continue;
        }
        _modules[r][6] = (r % 2 == 0);
      }

      for (var c = 8; c < _moduleCount - 8; c += 1) {
        if (_modules[6][c] != null) {
          continue;
        }
        _modules[6][c] = (c % 2 == 0);
      }
    };

    var setupPositionAdjustPattern = function() {

      var pos = QRUtil.getPatternPosition(_typeNumber);

      for (var i = 0; i < pos.length; i += 1) {

        for (var j = 0; j < pos.length; j += 1) {

          var row = pos[i];
          var col = pos[j];

          if (_modules[row][col] != null) {
            continue;
          }

          for (var r = -2; r <= 2; r += 1) {

            for (var c = -2; c <= 2; c += 1) {

              if (r == -2 || r == 2 || c == -2 || c == 2
                  || (r == 0 && c == 0) ) {
                _modules[row + r][col + c] = true;
              } else {
                _modules[row + r][col + c] = false;
              }
            }
          }
        }
      }
    };

    var setupTypeNumber = function(test) {

      var bits = QRUtil.getBCHTypeNumber(_typeNumber);

      for (var i = 0; i < 18; i += 1) {
        var mod = (!test && ( (bits >> i) & 1) == 1);
        _modules[Math.floor(i / 3)][i % 3 + _moduleCount - 8 - 3] = mod;
      }

      for (var i = 0; i < 18; i += 1) {
        var mod = (!test && ( (bits >> i) & 1) == 1);
        _modules[i % 3 + _moduleCount - 8 - 3][Math.floor(i / 3)] = mod;
      }
    };

    var setupTypeInfo = function(test, maskPattern) {

      var data = (_errorCorrectionLevel << 3) | maskPattern;
      var bits = QRUtil.getBCHTypeInfo(data);

      // vertical
      for (var i = 0; i < 15; i += 1) {

        var mod = (!test && ( (bits >> i) & 1) == 1);

        if (i < 6) {
          _modules[i][8] = mod;
        } else if (i < 8) {
          _modules[i + 1][8] = mod;
        } else {
          _modules[_moduleCount - 15 + i][8] = mod;
        }
      }

      // horizontal
      for (var i = 0; i < 15; i += 1) {

        var mod = (!test && ( (bits >> i) & 1) == 1);

        if (i < 8) {
          _modules[8][_moduleCount - i - 1] = mod;
        } else if (i < 9) {
          _modules[8][15 - i - 1 + 1] = mod;
        } else {
          _modules[8][15 - i - 1] = mod;
        }
      }

      // fixed module
      _modules[_moduleCount - 8][8] = (!test);
    };

    var mapData = function(data, maskPattern) {

      var inc = -1;
      var row = _moduleCount - 1;
      var bitIndex = 7;
      var byteIndex = 0;
      var maskFunc = QRUtil.getMaskFunction(maskPattern);

      for (var col = _moduleCount - 1; col > 0; col -= 2) {

        if (col == 6) col -= 1;

        while (true) {

          for (var c = 0; c < 2; c += 1) {

            if (_modules[row][col - c] == null) {

              var dark = false;

              if (byteIndex < data.length) {
                dark = ( ( (data[byteIndex] >>> bitIndex) & 1) == 1);
              }

              var mask = maskFunc(row, col - c);

              if (mask) {
                dark = !dark;
              }

              _modules[row][col - c] = dark;
              bitIndex -= 1;

              if (bitIndex == -1) {
                byteIndex += 1;
                bitIndex = 7;
              }
            }
          }

          row += inc;

          if (row < 0 || _moduleCount <= row) {
            row -= inc;
            inc = -inc;
            break;
          }
        }
      }
    };

    var createBytes = function(buffer, rsBlocks) {

      var offset = 0;

      var maxDcCount = 0;
      var maxEcCount = 0;

      var dcdata = new Array(rsBlocks.length);
      var ecdata = new Array(rsBlocks.length);

      for (var r = 0; r < rsBlocks.length; r += 1) {

        var dcCount = rsBlocks[r].dataCount;
        var ecCount = rsBlocks[r].totalCount - dcCount;

        maxDcCount = Math.max(maxDcCount, dcCount);
        maxEcCount = Math.max(maxEcCount, ecCount);

        dcdata[r] = new Array(dcCount);

        for (var i = 0; i < dcdata[r].length; i += 1) {
          dcdata[r][i] = 0xff & buffer.getBuffer()[i + offset];
        }
        offset += dcCount;

        var rsPoly = QRUtil.getErrorCorrectPolynomial(ecCount);
        var rawPoly = qrPolynomial(dcdata[r], rsPoly.getLength() - 1);

        var modPoly = rawPoly.mod(rsPoly);
        ecdata[r] = new Array(rsPoly.getLength() - 1);
        for (var i = 0; i < ecdata[r].length; i += 1) {
          var modIndex = i + modPoly.getLength() - ecdata[r].length;
          ecdata[r][i] = (modIndex >= 0)? modPoly.getAt(modIndex) : 0;
        }
      }

      var totalCodeCount = 0;
      for (var i = 0; i < rsBlocks.length; i += 1) {
        totalCodeCount += rsBlocks[i].totalCount;
      }

      var data = new Array(totalCodeCount);
      var index = 0;

      for (var i = 0; i < maxDcCount; i += 1) {
        for (var r = 0; r < rsBlocks.length; r += 1) {
          if (i < dcdata[r].length) {
            data[index] = dcdata[r][i];
            index += 1;
          }
        }
      }

      for (var i = 0; i < maxEcCount; i += 1) {
        for (var r = 0; r < rsBlocks.length; r += 1) {
          if (i < ecdata[r].length) {
            data[index] = ecdata[r][i];
            index += 1;
          }
        }
      }

      return data;
    };

    var createData = function(typeNumber, errorCorrectionLevel, dataList) {

      var rsBlocks = QRRSBlock.getRSBlocks(typeNumber, errorCorrectionLevel);

      var buffer = qrBitBuffer();

      for (var i = 0; i < dataList.length; i += 1) {
        var data = dataList[i];
        buffer.put(data.getMode(), 4);
        buffer.put(data.getLength(), QRUtil.getLengthInBits(data.getMode(), typeNumber) );
        data.write(buffer);
      }

      // calc num max data.
      var totalDataCount = 0;
      for (var i = 0; i < rsBlocks.length; i += 1) {
        totalDataCount += rsBlocks[i].dataCount;
      }

      if (buffer.getLengthInBits() > totalDataCount * 8) {
        throw 'code length overflow. ('
          + buffer.getLengthInBits()
          + '>'
          + totalDataCount * 8
          + ')';
      }

      // end code
      if (buffer.getLengthInBits() + 4 <= totalDataCount * 8) {
        buffer.put(0, 4);
      }

      // padding
      while (buffer.getLengthInBits() % 8 != 0) {
        buffer.putBit(false);
      }

      // padding
      while (true) {

        if (buffer.getLengthInBits() >= totalDataCount * 8) {
          break;
        }
        buffer.put(PAD0, 8);

        if (buffer.getLengthInBits() >= totalDataCount * 8) {
          break;
        }
        buffer.put(PAD1, 8);
      }

      return createBytes(buffer, rsBlocks);
    };

    _this.addData = function(data, mode) {

      mode = mode || 'Byte';

      var newData = null;

      switch(mode) {
      case 'Numeric' :
        newData = qrNumber(data);
        break;
      case 'Alphanumeric' :
        newData = qrAlphaNum(data);
        break;
      case 'Byte' :
        newData = qr8BitByte(data);
        break;
      case 'Kanji' :
        newData = qrKanji(data);
        break;
      default :
        throw 'mode:' + mode;
      }

      _dataList.push(newData);
      _dataCache = null;
    };

    _this.isDark = function(row, col) {
      if (row < 0 || _moduleCount <= row || col < 0 || _moduleCount <= col) {
        throw row + ',' + col;
      }
      return _modules[row][col];
    };

    _this.getModuleCount = function() {
      return _moduleCount;
    };

    _this.make = function() {
      if (_typeNumber < 1) {
        var typeNumber = 1;

        for (; typeNumber < 40; typeNumber++) {
          var rsBlocks = QRRSBlock.getRSBlocks(typeNumber, _errorCorrectionLevel);
          var buffer = qrBitBuffer();

          for (var i = 0; i < _dataList.length; i++) {
            var data = _dataList[i];
            buffer.put(data.getMode(), 4);
            buffer.put(data.getLength(), QRUtil.getLengthInBits(data.getMode(), typeNumber) );
            data.write(buffer);
          }

          var totalDataCount = 0;
          for (var i = 0; i < rsBlocks.length; i++) {
            totalDataCount += rsBlocks[i].dataCount;
          }

          if (buffer.getLengthInBits() <= totalDataCount * 8) {
            break;
          }
        }

        _typeNumber = typeNumber;
      }

      makeImpl(false, getBestMaskPattern() );
    };

    _this.createTableTag = function(cellSize, margin) {

      cellSize = cellSize || 2;
      margin = (typeof margin == 'undefined')? cellSize * 4 : margin;

      var qrHtml = '';

      qrHtml += '<table style="';
      qrHtml += ' border-width: 0px; border-style: none;';
      qrHtml += ' border-collapse: collapse;';
      qrHtml += ' padding: 0px; margin: ' + margin + 'px;';
      qrHtml += '">';
      qrHtml += '<tbody>';

      for (var r = 0; r < _this.getModuleCount(); r += 1) {

        qrHtml += '<tr>';

        for (var c = 0; c < _this.getModuleCount(); c += 1) {
          qrHtml += '<td style="';
          qrHtml += ' border-width: 0px; border-style: none;';
          qrHtml += ' border-collapse: collapse;';
          qrHtml += ' padding: 0px; margin: 0px;';
          qrHtml += ' width: ' + cellSize + 'px;';
          qrHtml += ' height: ' + cellSize + 'px;';
          qrHtml += ' background-color: ';
          qrHtml += _this.isDark(r, c)? '#000000' : '#ffffff';
          qrHtml += ';';
          qrHtml += '"/>';
        }

        qrHtml += '</tr>';
      }

      qrHtml += '</tbody>';
      qrHtml += '</table>';

      return qrHtml;
    };

    _this.createSvgTag = function(cellSize, margin, alt, title) {

      var opts = {};
      if (typeof arguments[0] == 'object') {
        // Called by options.
        opts = arguments[0];
        // overwrite cellSize and margin.
        cellSize = opts.cellSize;
        margin = opts.margin;
        alt = opts.alt;
        title = opts.title;
      }

      cellSize = cellSize || 2;
      margin = (typeof margin == 'undefined')? cellSize * 4 : margin;

      // Compose alt property surrogate
      alt = (typeof alt === 'string') ? {text: alt} : alt || {};
      alt.text = alt.text || null;
      alt.id = (alt.text) ? alt.id || 'qrcode-description' : null;

      // Compose title property surrogate
      title = (typeof title === 'string') ? {text: title} : title || {};
      title.text = title.text || null;
      title.id = (title.text) ? title.id || 'qrcode-title' : null;

      var size = _this.getModuleCount() * cellSize + margin * 2;
      var c, mc, r, mr, qrSvg='', rect;

      rect = 'l' + cellSize + ',0 0,' + cellSize +
        ' -' + cellSize + ',0 0,-' + cellSize + 'z ';

      qrSvg += '<svg version="1.1" xmlns="http://www.w3.org/2000/svg"';
      qrSvg += !opts.scalable ? ' width="' + size + 'px" height="' + size + 'px"' : '';
      qrSvg += ' viewBox="0 0 ' + size + ' ' + size + '" ';
      qrSvg += ' preserveAspectRatio="xMinYMin meet"';
      qrSvg += (title.text || alt.text) ? ' role="img" aria-labelledby="' +
          escapeXml([title.id, alt.id].join(' ').trim() ) + '"' : '';
      qrSvg += '>';
      qrSvg += (title.text) ? '<title id="' + escapeXml(title.id) + '">' +
          escapeXml(title.text) + '</title>' : '';
      qrSvg += (alt.text) ? '<description id="' + escapeXml(alt.id) + '">' +
          escapeXml(alt.text) + '</description>' : '';
      qrSvg += '<rect width="100%" height="100%" fill="white" cx="0" cy="0"/>';
      qrSvg += '<path d="';

      for (r = 0; r < _this.getModuleCount(); r += 1) {
        mr = r * cellSize + margin;
        for (c = 0; c < _this.getModuleCount(); c += 1) {
          if (_this.isDark(r, c) ) {
            mc = c*cellSize+margin;
            qrSvg += 'M' + mc + ',' + mr + rect;
          }
        }
      }

      qrSvg += '" stroke="transparent" fill="black"/>';
      qrSvg += '</svg>';

      return qrSvg;
    };

    _this.createDataURL = function(cellSize, margin) {

      cellSize = cellSize || 2;
      margin = (typeof margin == 'undefined')? cellSize * 4 : margin;

      var size = _this.getModuleCount() * cellSize + margin * 2;
      var min = margin;
      var max = size - margin;

      return createDataURL(size, size, function(x, y) {
        if (min <= x && x < max && min <= y && y < max) {
          var c = Math.floor( (x - min) / cellSize);
          var r = Math.floor( (y - min) / cellSize);
          return _this.isDark(r, c)? 0 : 1;
        } else {
          return 1;
        }
      } );
    };

    _this.createImgTag = function(cellSize, margin, alt) {

      cellSize = cellSize || 2;
      margin = (typeof margin == 'undefined')? cellSize * 4 : margin;

      var size = _this.getModuleCount() * cellSize + margin * 2;

      var img = '';
      img += '<img';
      img += '\u0020src="';
      img += _this.createDataURL(cellSize, margin);
      img += '"';
      img += '\u0020width="';
      img += size;
      img += '"';
      img += '\u0020height="';
      img += size;
      img += '"';
      if (alt) {
        img += '\u0020alt="';
        img += escapeXml(alt);
        img += '"';
      }
      img += '/>';

      return img;
    };

    var escapeXml = function(s) {
      var escaped = '';
      for (var i = 0; i < s.length; i += 1) {
        var c = s.charAt(i);
        switch(c) {
        case '<': escaped += '&lt;'; break;
        case '>': escaped += '&gt;'; break;
        case '&': escaped += '&amp;'; break;
        case '"': escaped += '&quot;'; break;
        default : escaped += c; break;
        }
      }
      return escaped;
    };

    var _createHalfASCII = function(margin) {
      var cellSize = 1;
      margin = (typeof margin == 'undefined')? cellSize * 2 : margin;

      var size = _this.getModuleCount() * cellSize + margin * 2;
      var min = margin;
      var max = size - margin;

      var y, x, r1, r2, p;

      var blocks = {
        '██': '█',
        '█ ': '▀',
        ' █': '▄',
        '  ': ' '
      };

      var blocksLastLineNoMargin = {
        '██': '▀',
        '█ ': '▀',
        ' █': ' ',
        '  ': ' '
      };

      var ascii = '';
      for (y = 0; y < size; y += 2) {
        r1 = Math.floor((y - min) / cellSize);
        r2 = Math.floor((y + 1 - min) / cellSize);
        for (x = 0; x < size; x += 1) {
          p = '█';

          if (min <= x && x < max && min <= y && y < max && _this.isDark(r1, Math.floor((x - min) / cellSize))) {
            p = ' ';
          }

          if (min <= x && x < max && min <= y+1 && y+1 < max && _this.isDark(r2, Math.floor((x - min) / cellSize))) {
            p += ' ';
          }
          else {
            p += '█';
          }

          // Output 2 characters per pixel, to create full square. 1 character per pixels gives only half width of square.
          ascii += (margin < 1 && y+1 >= max) ? blocksLastLineNoMargin[p] : blocks[p];
        }

        ascii += '\n';
      }

      if (size % 2 && margin > 0) {
        return ascii.substring(0, ascii.length - size - 1) + Array(size+1).join('▀');
      }

      return ascii.substring(0, ascii.length-1);
    };

    _this.createASCII = function(cellSize, margin) {
      cellSize = cellSize || 1;

      if (cellSize < 2) {
        return _createHalfASCII(margin);
      }

      cellSize -= 1;
      margin = (typeof margin == 'undefined')? cellSize * 2 : margin;

      var size = _this.getModuleCount() * cellSize + margin * 2;
      var min = margin;
      var max = size - margin;

      var y, x, r, p;

      var white = Array(cellSize+1).join('██');
      var black = Array(cellSize+1).join('  ');

      var ascii = '';
      var line = '';
      for (y = 0; y < size; y += 1) {
        r = Math.floor( (y - min) / cellSize);
        line = '';
        for (x = 0; x < size; x += 1) {
          p = 1;

          if (min <= x && x < max && min <= y && y < max && _this.isDark(r, Math.floor((x - min) / cellSize))) {
            p = 0;
          }

          // Output 2 characters per pixel, to create full square. 1 character per pixels gives only half width of square.
          line += p ? white : black;
        }

        for (r = 0; r < cellSize; r += 1) {
          ascii += line + '\n';
        }
      }

      return ascii.substring(0, ascii.length-1);
    };

    _this.renderTo2dContext = function(context, cellSize) {
      cellSize = cellSize || 2;
      var length = _this.getModuleCount();
      for (var row = 0; row < length; row++) {
        for (var col = 0; col < length; col++) {
          context.fillStyle = _this.isDark(row, col) ? 'black' : 'white';
          context.fillRect(row * cellSize, col * cellSize, cellSize, cellSize);
        }
      }
    }

    return _this;
  };

  //---------------------------------------------------------------------
  // qrcode.stringToBytes
  //---------------------------------------------------------------------

  qrcode.stringToBytesFuncs = {
    'default' : function(s) {
      var bytes = [];
      for (var i = 0; i < s.length; i += 1) {
        var c = s.charCodeAt(i);
        bytes.push(c & 0xff);
      }
      return bytes;
    }
  };

  qrcode.stringToBytes = qrcode.stringToBytesFuncs['default'];

  //---------------------------------------------------------------------
  // qrcode.createStringToBytes
  //---------------------------------------------------------------------

  /**
   * @param unicodeData base64 string of byte array.
   * [16bit Unicode],[16bit Bytes], ...
   * @param numChars
   */
  qrcode.createStringToBytes = function(unicodeData, numChars) {

    // create conversion map.

    var unicodeMap = function() {

      var bin = base64DecodeInputStream(unicodeData);
      var read = function() {
        var b = bin.read();
        if (b == -1) throw 'eof';
        return b;
      };

      var count = 0;
      var unicodeMap = {};
      while (true) {
        var b0 = bin.read();
        if (b0 == -1) break;
        var b1 = read();
        var b2 = read();
        var b3 = read();
        var k = String.fromCharCode( (b0 << 8) | b1);
        var v = (b2 << 8) | b3;
        unicodeMap[k] = v;
        count += 1;
      }
      if (count != numChars) {
        throw count + ' != ' + numChars;
      }

      return unicodeMap;
    }();

    var unknownChar = '?'.charCodeAt(0);

    return function(s) {
      var bytes = [];
      for (var i = 0; i < s.length; i += 1) {
        var c = s.charCodeAt(i);
        if (c < 128) {
          bytes.push(c);
        } else {
          var b = unicodeMap[s.charAt(i)];
          if (typeof b == 'number') {
            if ( (b & 0xff) == b) {
              // 1byte
              bytes.push(b);
            } else {
              // 2bytes
              bytes.push(b >>> 8);
              bytes.push(b & 0xff);
            }
          } else {
            bytes.push(unknownChar);
          }
        }
      }
      return bytes;
    };
  };

  //---------------------------------------------------------------------
  // QRMode
  //---------------------------------------------------------------------

  var QRMode = {
    MODE_NUMBER :    1 << 0,
    MODE_ALPHA_NUM : 1 << 1,
    MODE_8BIT_BYTE : 1 << 2,
    MODE_KANJI :     1 << 3
  };

  //---------------------------------------------------------------------
  // QRErrorCorrectionLevel
  //---------------------------------------------------------------------

  var QRErrorCorrectionLevel = {
    L : 1,
    M : 0,
    Q : 3,
    H : 2
  };

  //---------------------------------------------------------------------
  // QRMaskPattern
  //---------------------------------------------------------------------

  var QRMaskPattern = {
    PATTERN000 : 0,
    PATTERN001 : 1,
    PATTERN010 : 2,
    PATTERN011 : 3,
    PATTERN100 : 4,
    PATTERN101 : 5,
    PATTERN110 : 6,
    PATTERN111 : 7
  };

  //---------------------------------------------------------------------
  // QRUtil
  //---------------------------------------------------------------------

  var QRUtil = function() {

    var PATTERN_POSITION_TABLE = [
      [],
      [6, 18],
      [6, 22],
      [6, 26],
      [6, 30],
      [6, 34],
      [6, 22, 38],
      [6, 24, 42],
      [6, 26, 46],
      [6, 28, 50],
      [6, 30, 54],
      [6, 32, 58],
      [6, 34, 62],
      [6, 26, 46, 66],
      [6, 26, 48, 70],
      [6, 26, 50, 74],
      [6, 30, 54, 78],
      [6, 30, 56, 82],
      [6, 30, 58, 86],
      [6, 34, 62, 90],
      [6, 28, 50, 72, 94],
      [6, 26, 50, 74, 98],
      [6, 30, 54, 78, 102],
      [6, 28, 54, 80, 106],
      [6, 32, 58, 84, 110],
      [6, 30, 58, 86, 114],
      [6, 34, 62, 90, 118],
      [6, 26, 50, 74, 98, 122],
      [6, 30, 54, 78, 102, 126],
      [6, 26, 52, 78, 104, 130],
      [6, 30, 56, 82, 108, 134],
      [6, 34, 60, 86, 112, 138],
      [6, 30, 58, 86, 114, 142],
      [6, 34, 62, 90, 118, 146],
      [6, 30, 54, 78, 102, 126, 150],
      [6, 24, 50, 76, 102, 128, 154],
      [6, 28, 54, 80, 106, 132, 158],
      [6, 32, 58, 84, 110, 136, 162],
      [6, 26, 54, 82, 110, 138, 166],
      [6, 30, 58, 86, 114, 142, 170]
    ];
    var G15 = (1 << 10) | (1 << 8) | (1 << 5) | (1 << 4) | (1 << 2) | (1 << 1) | (1 << 0);
    var G18 = (1 << 12) | (1 << 11) | (1 << 10) | (1 << 9) | (1 << 8) | (1 << 5) | (1 << 2) | (1 << 0);
    var G15_MASK = (1 << 14) | (1 << 12) | (1 << 10) | (1 << 4) | (1 << 1);

    var _this = {};

    var getBCHDigit = function(data) {
      var digit = 0;
      while (data != 0) {
        digit += 1;
        data >>>= 1;
      }
      return digit;
    };

    _this.getBCHTypeInfo = function(data) {
      var d = data << 10;
      while (getBCHDigit(d) - getBCHDigit(G15) >= 0) {
        d ^= (G15 << (getBCHDigit(d) - getBCHDigit(G15) ) );
      }
      return ( (data << 10) | d) ^ G15_MASK;
    };

    _this.getBCHTypeNumber = function(data) {
      var d = data << 12;
      while (getBCHDigit(d) - getBCHDigit(G18) >= 0) {
        d ^= (G18 << (getBCHDigit(d) - getBCHDigit(G18) ) );
      }
      return (data << 12) | d;
    };

    _this.getPatternPosition = function(typeNumber) {
      return PATTERN_POSITION_TABLE[typeNumber - 1];
    };

    _this.getMaskFunction = function(maskPattern) {

      switch (maskPattern) {

      case QRMaskPattern.PATTERN000 :
        return function(i, j) { return (i + j) % 2 == 0; };
      case QRMaskPattern.PATTERN001 :
        return function(i, j) { return i % 2 == 0; };
      case QRMaskPattern.PATTERN010 :
        return function(i, j) { return j % 3 == 0; };
      case QRMaskPattern.PATTERN011 :
        return function(i, j) { return (i + j) % 3 == 0; };
      case QRMaskPattern.PATTERN100 :
        return function(i, j) { return (Math.floor(i / 2) + Math.floor(j / 3) ) % 2 == 0; };
      case QRMaskPattern.PATTERN101 :
        return function(i, j) { return (i * j) % 2 + (i * j) % 3 == 0; };
      case QRMaskPattern.PATTERN110 :
        return function(i, j) { return ( (i * j) % 2 + (i * j) % 3) % 2 == 0; };
      case QRMaskPattern.PATTERN111 :
        return function(i, j) { return ( (i * j) % 3 + (i + j) % 2) % 2 == 0; };

      default :
        throw 'bad maskPattern:' + maskPattern;
      }
    };

    _this.getErrorCorrectPolynomial = function(errorCorrectLength) {
      var a = qrPolynomial([1], 0);
      for (var i = 0; i < errorCorrectLength; i += 1) {
        a = a.multiply(qrPolynomial([1, QRMath.gexp(i)], 0) );
      }
      return a;
    };

    _this.getLengthInBits = function(mode, type) {

      if (1 <= type && type < 10) {

        // 1 - 9

        switch(mode) {
        case QRMode.MODE_NUMBER    : return 10;
        case QRMode.MODE_ALPHA_NUM : return 9;
        case QRMode.MODE_8BIT_BYTE : return 8;
        case QRMode.MODE_KANJI     : return 8;
        default :
          throw 'mode:' + mode;
        }

      } else if (type < 27) {

        // 10 - 26

        switch(mode) {
        case QRMode.MODE_NUMBER    : return 12;
        case QRMode.MODE_ALPHA_NUM : return 11;
        case QRMode.MODE_8BIT_BYTE : return 16;
        case QRMode.MODE_KANJI     : return 10;
        default :
          throw 'mode:' + mode;
        }

      } else if (type < 41) {

        // 27 - 40

        switch(mode) {
        case QRMode.MODE_NUMBER    : return 14;
        case QRMode.MODE_ALPHA_NUM : return 13;
        case QRMode.MODE_8BIT_BYTE : return 16;
        case QRMode.MODE_KANJI     : return 12;
        default :
          throw 'mode:' + mode;
        }

      } else {
        throw 'type:' + type;
      }
    };

    _this.getLostPoint = function(qrcode) {

      var moduleCount = qrcode.getModuleCount();

      var lostPoint = 0;

      // LEVEL1

      for (var row = 0; row < moduleCount; row += 1) {
        for (var col = 0; col < moduleCount; col += 1) {

          var sameCount = 0;
          var dark = qrcode.isDark(row, col);

          for (var r = -1; r <= 1; r += 1) {

            if (row + r < 0 || moduleCount <= row + r) {
              continue;
            }

            for (var c = -1; c <= 1; c += 1) {

              if (col + c < 0 || moduleCount <= col + c) {
                continue;
              }

              if (r == 0 && c == 0) {
                continue;
              }

              if (dark == qrcode.isDark(row + r, col + c) ) {
                sameCount += 1;
              }
            }
          }

          if (sameCount > 5) {
            lostPoint += (3 + sameCount - 5);
          }
        }
      };

      // LEVEL2

      for (var row = 0; row < moduleCount - 1; row += 1) {
        for (var col = 0; col < moduleCount - 1; col += 1) {
          var count = 0;
          if (qrcode.isDark(row, col) ) count += 1;
          if (qrcode.isDark(row + 1, col) ) count += 1;
          if (qrcode.isDark(row, col + 1) ) count += 1;
          if (qrcode.isDark(row + 1, col + 1) ) count += 1;
          if (count == 0 || count == 4) {
            lostPoint += 3;
          }
        }
      }

      // LEVEL3

      for (var row = 0; row < moduleCount; row += 1) {
        for (var col = 0; col < moduleCount - 6; col += 1) {
          if (qrcode.isDark(row, col)
              && !qrcode.isDark(row, col + 1)
              &&  qrcode.isDark(row, col + 2)
              &&  qrcode.isDark(row, col + 3)
              &&  qrcode.isDark(row, col + 4)
              && !qrcode.isDark(row, col + 5)
              &&  qrcode.isDark(row, col + 6) ) {
            lostPoint += 40;
          }
        }
      }

      for (var col = 0; col < moduleCount; col += 1) {
        for (var row = 0; row < moduleCount - 6; row += 1) {
          if (qrcode.isDark(row, col)
              && !qrcode.isDark(row + 1, col)
              &&  qrcode.isDark(row + 2, col)
              &&  qrcode.isDark(row + 3, col)
              &&  qrcode.isDark(row + 4, col)
              && !qrcode.isDark(row + 5, col)
              &&  qrcode.isDark(row + 6, col) ) {
            lostPoint += 40;
          }
        }
      }

      // LEVEL4

      var darkCount = 0;

      for (var col = 0; col < moduleCount; col += 1) {
        for (var row = 0; row < moduleCount; row += 1) {
          if (qrcode.isDark(row, col) ) {
            darkCount += 1;
          }
        }
      }

      var ratio = Math.abs(100 * darkCount / moduleCount / moduleCount - 50) / 5;
      lostPoint += ratio * 10;

      return lostPoint;
    };

    return _this;
  }();

  //---------------------------------------------------------------------
  // QRMath
  //---------------------------------------------------------------------

  var QRMath = function() {

    var EXP_TABLE = new Array(256);
    var LOG_TABLE = new Array(256);

    // initialize tables
    for (var i = 0; i < 8; i += 1) {
      EXP_TABLE[i] = 1 << i;
    }
    for (var i = 8; i < 256; i += 1) {
      EXP_TABLE[i] = EXP_TABLE[i - 4]
        ^ EXP_TABLE[i - 5]
        ^ EXP_TABLE[i - 6]
        ^ EXP_TABLE[i - 8];
    }
    for (var i = 0; i < 255; i += 1) {
      LOG_TABLE[EXP_TABLE[i] ] = i;
    }

    var _this = {};

    _this.glog = function(n) {

      if (n < 1) {
        throw 'glog(' + n + ')';
      }

      return LOG_TABLE[n];
    };

    _this.gexp = function(n) {

      while (n < 0) {
        n += 255;
      }

      while (n >= 256) {
        n -= 255;
      }

      return EXP_TABLE[n];
    };

    return _this;
  }();

  //---------------------------------------------------------------------
  // qrPolynomial
  //---------------------------------------------------------------------

  function qrPolynomial(num, shift) {

    if (typeof num.length == 'undefined') {
      throw num.length + '/' + shift;
    }

    var _num = function() {
      var offset = 0;
      while (offset < num.length && num[offset] == 0) {
        offset += 1;
      }
      var _num = new Array(num.length - offset + shift);
      for (var i = 0; i < num.length - offset; i += 1) {
        _num[i] = num[i + offset];
      }
      return _num;
    }();

    var _this = {};

    _this.getAt = function(index) {
      return _num[index];
    };

    _this.getLength = function() {
      return _num.length;
    };

    _this.multiply = function(e) {

      var num = new Array(_this.getLength() + e.getLength() - 1);

      for (var i = 0; i < _this.getLength(); i += 1) {
        for (var j = 0; j < e.getLength(); j += 1) {
          num[i + j] ^= QRMath.gexp(QRMath.glog(_this.getAt(i) ) + QRMath.glog(e.getAt(j) ) );
        }
      }

      return qrPolynomial(num, 0);
    };

    _this.mod = function(e) {

      if (_this.getLength() - e.getLength() < 0) {
        return _this;
      }

      var ratio = QRMath.glog(_this.getAt(0) ) - QRMath.glog(e.getAt(0) );

      var num = new Array(_this.getLength() );
      for (var i = 0; i < _this.getLength(); i += 1) {
        num[i] = _this.getAt(i);
      }

      for (var i = 0; i < e.getLength(); i += 1) {
        num[i] ^= QRMath.gexp(QRMath.glog(e.getAt(i) ) + ratio);
      }

      // recursive call
      return qrPolynomial(num, 0).mod(e);
    };

    return _this;
  };

  //---------------------------------------------------------------------
  // QRRSBlock
  //---------------------------------------------------------------------

  var QRRSBlock = function() {

    var RS_BLOCK_TABLE = [

      // L
      // M
      // Q
      // H

      // 1
      [1, 26, 19],
      [1, 26, 16],
      [1, 26, 13],
      [1, 26, 9],

      // 2
      [1, 44, 34],
      [1, 44, 28],
      [1, 44, 22],
      [1, 44, 16],

      // 3
      [1, 70, 55],
      [1, 70, 44],
      [2, 35, 17],
      [2, 35, 13],

      // 4
      [1, 100, 80],
      [2, 50, 32],
      [2, 50, 24],
      [4, 25, 9],

      // 5
      [1, 134, 108],
      [2, 67, 43],
      [2, 33, 15, 2, 34, 16],
      [2, 33, 11, 2, 34, 12],

      // 6
      [2, 86, 68],
      [4, 43, 27],
      [4, 43, 19],
      [4, 43, 15],

      // 7
      [2, 98, 78],
      [4, 49, 31],
      [2, 32, 14, 4, 33, 15],
      [4, 39, 13, 1, 40, 14],

      // 8
      [2, 121, 97],
      [2, 60, 38, 2, 61, 39],
      [4, 40, 18, 2, 41, 19],
      [4, 40, 14, 2, 41, 15],

      // 9
      [2, 146, 116],
      [3, 58, 36, 2, 59, 37],
      [4, 36, 16, 4, 37, 17],
      [4, 36, 12, 4, 37, 13],

      // 10
      [2, 86, 68, 2, 87, 69],
      [4, 69, 43, 1, 70, 44],
      [6, 43, 19, 2, 44, 20],
      [6, 43, 15, 2, 44, 16],

      // 11
      [4, 101, 81],
      [1, 80, 50, 4, 81, 51],
      [4, 50, 22, 4, 51, 23],
      [3, 36, 12, 8, 37, 13],

      // 12
      [2, 116, 92, 2, 117, 93],
      [6, 58, 36, 2, 59, 37],
      [4, 46, 20, 6, 47, 21],
      [7, 42, 14, 4, 43, 15],

      // 13
      [4, 133, 107],
      [8, 59, 37, 1, 60, 38],
      [8, 44, 20, 4, 45, 21],
      [12, 33, 11, 4, 34, 12],

      // 14
      [3, 145, 115, 1, 146, 116],
      [4, 64, 40, 5, 65, 41],
      [11, 36, 16, 5, 37, 17],
      [11, 36, 12, 5, 37, 13],

      // 15
      [5, 109, 87, 1, 110, 88],
      [5, 65, 41, 5, 66, 42],
      [5, 54, 24, 7, 55, 25],
      [11, 36, 12, 7, 37, 13],

      // 16
      [5, 122, 98, 1, 123, 99],
      [7, 73, 45, 3, 74, 46],
      [15, 43, 19, 2, 44, 20],
      [3, 45, 15, 13, 46, 16],

      // 17
      [1, 135, 107, 5, 136, 108],
      [10, 74, 46, 1, 75, 47],
      [1, 50, 22, 15, 51, 23],
      [2, 42, 14, 17, 43, 15],

      // 18
      [5, 150, 120, 1, 151, 121],
      [9, 69, 43, 4, 70, 44],
      [17, 50, 22, 1, 51, 23],
      [2, 42, 14, 19, 43, 15],

      // 19
      [3, 141, 113, 4, 142, 114],
      [3, 70, 44, 11, 71, 45],
      [17, 47, 21, 4, 48, 22],
      [9, 39, 13, 16, 40, 14],

      // 20
      [3, 135, 107, 5, 136, 108],
      [3, 67, 41, 13, 68, 42],
      [15, 54, 24, 5, 55, 25],
      [15, 43, 15, 10, 44, 16],

      // 21
      [4, 144, 116, 4, 145, 117],
      [17, 68, 42],
      [17, 50, 22, 6, 51, 23],
      [19, 46, 16, 6, 47, 17],

      // 22
      [2, 139, 111, 7, 140, 112],
      [17, 74, 46],
      [7, 54, 24, 16, 55, 25],
      [34, 37, 13],

      // 23
      [4, 151, 121, 5, 152, 122],
      [4, 75, 47, 14, 76, 48],
      [11, 54, 24, 14, 55, 25],
      [16, 45, 15, 14, 46, 16],

      // 24
      [6, 147, 117, 4, 148, 118],
      [6, 73, 45, 14, 74, 46],
      [11, 54, 24, 16, 55, 25],
      [30, 46, 16, 2, 47, 17],

      // 25
      [8, 132, 106, 4, 133, 107],
      [8, 75, 47, 13, 76, 48],
      [7, 54, 24, 22, 55, 25],
      [22, 45, 15, 13, 46, 16],

      // 26
      [10, 142, 114, 2, 143, 115],
      [19, 74, 46, 4, 75, 47],
      [28, 50, 22, 6, 51, 23],
      [33, 46, 16, 4, 47, 17],

      // 27
      [8, 152, 122, 4, 153, 123],
      [22, 73, 45, 3, 74, 46],
      [8, 53, 23, 26, 54, 24],
      [12, 45, 15, 28, 46, 16],

      // 28
      [3, 147, 117, 10, 148, 118],
      [3, 73, 45, 23, 74, 46],
      [4, 54, 24, 31, 55, 25],
      [11, 45, 15, 31, 46, 16],

      // 29
      [7, 146, 116, 7, 147, 117],
      [21, 73, 45, 7, 74, 46],
      [1, 53, 23, 37, 54, 24],
      [19, 45, 15, 26, 46, 16],

      // 30
      [5, 145, 115, 10, 146, 116],
      [19, 75, 47, 10, 76, 48],
      [15, 54, 24, 25, 55, 25],
      [23, 45, 15, 25, 46, 16],

      // 31
      [13, 145, 115, 3, 146, 116],
      [2, 74, 46, 29, 75, 47],
      [42, 54, 24, 1, 55, 25],
      [23, 45, 15, 28, 46, 16],

      // 32
      [17, 145, 115],
      [10, 74, 46, 23, 75, 47],
      [10, 54, 24, 35, 55, 25],
      [19, 45, 15, 35, 46, 16],

      // 33
      [17, 145, 115, 1, 146, 116],
      [14, 74, 46, 21, 75, 47],
      [29, 54, 24, 19, 55, 25],
      [11, 45, 15, 46, 46, 16],

      // 34
      [13, 145, 115, 6, 146, 116],
      [14, 74, 46, 23, 75, 47],
      [44, 54, 24, 7, 55, 25],
      [59, 46, 16, 1, 47, 17],

      // 35
      [12, 151, 121, 7, 152, 122],
      [12, 75, 47, 26, 76, 48],
      [39, 54, 24, 14, 55, 25],
      [22, 45, 15, 41, 46, 16],

      // 36
      [6, 151, 121, 14, 152, 122],
      [6, 75, 47, 34, 76, 48],
      [46, 54, 24, 10, 55, 25],
      [2, 45, 15, 64, 46, 16],

      // 37
      [17, 152, 122, 4, 153, 123],
      [29, 74, 46, 14, 75, 47],
      [49, 54, 24, 10, 55, 25],
      [24, 45, 15, 46, 46, 16],

      // 38
      [4, 152, 122, 18, 153, 123],
      [13, 74, 46, 32, 75, 47],
      [48, 54, 24, 14, 55, 25],
      [42, 45, 15, 32, 46, 16],

      // 39
      [20, 147, 117, 4, 148, 118],
      [40, 75, 47, 7, 76, 48],
      [43, 54, 24, 22, 55, 25],
      [10, 45, 15, 67, 46, 16],

      // 40
      [19, 148, 118, 6, 149, 119],
      [18, 75, 47, 31, 76, 48],
      [34, 54, 24, 34, 55, 25],
      [20, 45, 15, 61, 46, 16]
    ];

    var qrRSBlock = function(totalCount, dataCount) {
      var _this = {};
      _this.totalCount = totalCount;
      _this.dataCount = dataCount;
      return _this;
    };

    var _this = {};

    var getRsBlockTable = function(typeNumber, errorCorrectionLevel) {

      switch(errorCorrectionLevel) {
      case QRErrorCorrectionLevel.L :
        return RS_BLOCK_TABLE[(typeNumber - 1) * 4 + 0];
      case QRErrorCorrectionLevel.M :
        return RS_BLOCK_TABLE[(typeNumber - 1) * 4 + 1];
      case QRErrorCorrectionLevel.Q :
        return RS_BLOCK_TABLE[(typeNumber - 1) * 4 + 2];
      case QRErrorCorrectionLevel.H :
        return RS_BLOCK_TABLE[(typeNumber - 1) * 4 + 3];
      default :
        return undefined;
      }
    };

    _this.getRSBlocks = function(typeNumber, errorCorrectionLevel) {

      var rsBlock = getRsBlockTable(typeNumber, errorCorrectionLevel);

      if (typeof rsBlock == 'undefined') {
        throw 'bad rs block @ typeNumber:' + typeNumber +
            '/errorCorrectionLevel:' + errorCorrectionLevel;
      }

      var length = rsBlock.length / 3;

      var list = [];

      for (var i = 0; i < length; i += 1) {

        var count = rsBlock[i * 3 + 0];
        var totalCount = rsBlock[i * 3 + 1];
        var dataCount = rsBlock[i * 3 + 2];

        for (var j = 0; j < count; j += 1) {
          list.push(qrRSBlock(totalCount, dataCount) );
        }
      }

      return list;
    };

    return _this;
  }();

  //---------------------------------------------------------------------
  // qrBitBuffer
  //---------------------------------------------------------------------

  var qrBitBuffer = function() {

    var _buffer = [];
    var _length = 0;

    var _this = {};

    _this.getBuffer = function() {
      return _buffer;
    };

    _this.getAt = function(index) {
      var bufIndex = Math.floor(index / 8);
      return ( (_buffer[bufIndex] >>> (7 - index % 8) ) & 1) == 1;
    };

    _this.put = function(num, length) {
      for (var i = 0; i < length; i += 1) {
        _this.putBit( ( (num >>> (length - i - 1) ) & 1) == 1);
      }
    };

    _this.getLengthInBits = function() {
      return _length;
    };

    _this.putBit = function(bit) {

      var bufIndex = Math.floor(_length / 8);
      if (_buffer.length <= bufIndex) {
        _buffer.push(0);
      }

      if (bit) {
        _buffer[bufIndex] |= (0x80 >>> (_length % 8) );
      }

      _length += 1;
    };

    return _this;
  };

  //---------------------------------------------------------------------
  // qrNumber
  //---------------------------------------------------------------------

  var qrNumber = function(data) {

    var _mode = QRMode.MODE_NUMBER;
    var _data = data;

    var _this = {};

    _this.getMode = function() {
      return _mode;
    };

    _this.getLength = function(buffer) {
      return _data.length;
    };

    _this.write = function(buffer) {

      var data = _data;

      var i = 0;

      while (i + 2 < data.length) {
        buffer.put(strToNum(data.substring(i, i + 3) ), 10);
        i += 3;
      }

      if (i < data.length) {
        if (data.length - i == 1) {
          buffer.put(strToNum(data.substring(i, i + 1) ), 4);
        } else if (data.length - i == 2) {
          buffer.put(strToNum(data.substring(i, i + 2) ), 7);
        }
      }
    };

    var strToNum = function(s) {
      var num = 0;
      for (var i = 0; i < s.length; i += 1) {
        num = num * 10 + chatToNum(s.charAt(i) );
      }
      return num;
    };

    var chatToNum = function(c) {
      if ('0' <= c && c <= '9') {
        return c.charCodeAt(0) - '0'.charCodeAt(0);
      }
      throw 'illegal char :' + c;
    };

    return _this;
  };

  //---------------------------------------------------------------------
  // qrAlphaNum
  //---------------------------------------------------------------------

  var qrAlphaNum = function(data) {

    var _mode = QRMode.MODE_ALPHA_NUM;
    var _data = data;

    var _this = {};

    _this.getMode = function() {
      return _mode;
    };

    _this.getLength = function(buffer) {
      return _data.length;
    };

    _this.write = function(buffer) {

      var s = _data;

      var i = 0;

      while (i + 1 < s.length) {
        buffer.put(
          getCode(s.charAt(i) ) * 45 +
          getCode(s.charAt(i + 1) ), 11);
        i += 2;
      }

      if (i < s.length) {
        buffer.put(getCode(s.charAt(i) ), 6);
      }
    };

    var getCode = function(c) {

      if ('0' <= c && c <= '9') {
        return c.charCodeAt(0) - '0'.charCodeAt(0);
      } else if ('A' <= c && c <= 'Z') {
        return c.charCodeAt(0) - 'A'.charCodeAt(0) + 10;
      } else {
        switch (c) {
        case ' ' : return 36;
        case '$' : return 37;
        case '%' : return 38;
        case '*' : return 39;
        case '+' : return 40;
        case '-' : return 41;
        case '.' : return 42;
        case '/' : return 43;
        case ':' : return 44;
        default :
          throw 'illegal char :' + c;
        }
      }
    };

    return _this;
  };

  //---------------------------------------------------------------------
  // qr8BitByte
  //---------------------------------------------------------------------

  var qr8BitByte = function(data) {

    var _mode = QRMode.MODE_8BIT_BYTE;
    var _data = data;
    var _bytes = qrcode.stringToBytes(data);

    var _this = {};

    _this.getMode = function() {
      return _mode;
    };

    _this.getLength = function(buffer) {
      return _bytes.length;
    };

    _this.write = function(buffer) {
      for (var i = 0; i < _bytes.length; i += 1) {
        buffer.put(_bytes[i], 8);
      }
    };

    return _this;
  };

  //---------------------------------------------------------------------
  // qrKanji
  //---------------------------------------------------------------------

  var qrKanji = function(data) {

    var _mode = QRMode.MODE_KANJI;
    var _data = data;

    var stringToBytes = qrcode.stringToBytesFuncs['SJIS'];
    if (!stringToBytes) {
      throw 'sjis not supported.';
    }
    !function(c, code) {
      // self test for sjis support.
      var test = stringToBytes(c);
      if (test.length != 2 || ( (test[0] << 8) | test[1]) != code) {
        throw 'sjis not supported.';
      }
    }('\u53cb', 0x9746);

    var _bytes = stringToBytes(data);

    var _this = {};

    _this.getMode = function() {
      return _mode;
    };

    _this.getLength = function(buffer) {
      return ~~(_bytes.length / 2);
    };

    _this.write = function(buffer) {

      var data = _bytes;

      var i = 0;

      while (i + 1 < data.length) {

        var c = ( (0xff & data[i]) << 8) | (0xff & data[i + 1]);

        if (0x8140 <= c && c <= 0x9FFC) {
          c -= 0x8140;
        } else if (0xE040 <= c && c <= 0xEBBF) {
          c -= 0xC140;
        } else {
          throw 'illegal char at ' + (i + 1) + '/' + c;
        }

        c = ( (c >>> 8) & 0xff) * 0xC0 + (c & 0xff);

        buffer.put(c, 13);

        i += 2;
      }

      if (i < data.length) {
        throw 'illegal char at ' + (i + 1);
      }
    };

    return _this;
  };

  //=====================================================================
  // GIF Support etc.
  //

  //---------------------------------------------------------------------
  // byteArrayOutputStream
  //---------------------------------------------------------------------

  var byteArrayOutputStream = function() {

    var _bytes = [];

    var _this = {};

    _this.writeByte = function(b) {
      _bytes.push(b & 0xff);
    };

    _this.writeShort = function(i) {
      _this.writeByte(i);
      _this.writeByte(i >>> 8);
    };

    _this.writeBytes = function(b, off, len) {
      off = off || 0;
      len = len || b.length;
      for (var i = 0; i < len; i += 1) {
        _this.writeByte(b[i + off]);
      }
    };

    _this.writeString = function(s) {
      for (var i = 0; i < s.length; i += 1) {
        _this.writeByte(s.charCodeAt(i) );
      }
    };

    _this.toByteArray = function() {
      return _bytes;
    };

    _this.toString = function() {
      var s = '';
      s += '[';
      for (var i = 0; i < _bytes.length; i += 1) {
        if (i > 0) {
          s += ',';
        }
        s += _bytes[i];
      }
      s += ']';
      return s;
    };

    return _this;
  };

  //---------------------------------------------------------------------
  // base64EncodeOutputStream
  //---------------------------------------------------------------------

  var base64EncodeOutputStream = function() {

    var _buffer = 0;
    var _buflen = 0;
    var _length = 0;
    var _base64 = '';

    var _this = {};

    var writeEncoded = function(b) {
      _base64 += String.fromCharCode(encode(b & 0x3f) );
    };

    var encode = function(n) {
      if (n < 0) {
        // error.
      } else if (n < 26) {
        return 0x41 + n;
      } else if (n < 52) {
        return 0x61 + (n - 26);
      } else if (n < 62) {
        return 0x30 + (n - 52);
      } else if (n == 62) {
        return 0x2b;
      } else if (n == 63) {
        return 0x2f;
      }
      throw 'n:' + n;
    };

    _this.writeByte = function(n) {

      _buffer = (_buffer << 8) | (n & 0xff);
      _buflen += 8;
      _length += 1;

      while (_buflen >= 6) {
        writeEncoded(_buffer >>> (_buflen - 6) );
        _buflen -= 6;
      }
    };

    _this.flush = function() {

      if (_buflen > 0) {
        writeEncoded(_buffer << (6 - _buflen) );
        _buffer = 0;
        _buflen = 0;
      }

      if (_length % 3 != 0) {
        // padding
        var padlen = 3 - _length % 3;
        for (var i = 0; i < padlen; i += 1) {
          _base64 += '=';
        }
      }
    };

    _this.toString = function() {
      return _base64;
    };

    return _this;
  };

  //---------------------------------------------------------------------
  // base64DecodeInputStream
  //---------------------------------------------------------------------

  var base64DecodeInputStream = function(str) {

    var _str = str;
    var _pos = 0;
    var _buffer = 0;
    var _buflen = 0;

    var _this = {};

    _this.read = function() {

      while (_buflen < 8) {

        if (_pos >= _str.length) {
          if (_buflen == 0) {
            return -1;
          }
          throw 'unexpected end of file./' + _buflen;
        }

        var c = _str.charAt(_pos);
        _pos += 1;

        if (c == '=') {
          _buflen = 0;
          return -1;
        } else if (c.match(/^\s$/) ) {
          // ignore if whitespace.
          continue;
        }

        _buffer = (_buffer << 6) | decode(c.charCodeAt(0) );
        _buflen += 6;
      }

      var n = (_buffer >>> (_buflen - 8) ) & 0xff;
      _buflen -= 8;
      return n;
    };

    var decode = function(c) {
      if (0x41 <= c && c <= 0x5a) {
        return c - 0x41;
      } else if (0x61 <= c && c <= 0x7a) {
        return c - 0x61 + 26;
      } else if (0x30 <= c && c <= 0x39) {
        return c - 0x30 + 52;
      } else if (c == 0x2b) {
        return 62;
      } else if (c == 0x2f) {
        return 63;
      } else {
        throw 'c:' + c;
      }
    };

    return _this;
  };

  //---------------------------------------------------------------------
  // gifImage (B/W)
  //---------------------------------------------------------------------

  var gifImage = function(width, height) {

    var _width = width;
    var _height = height;
    var _data = new Array(width * height);

    var _this = {};

    _this.setPixel = function(x, y, pixel) {
      _data[y * _width + x] = pixel;
    };

    _this.write = function(out) {

      //---------------------------------
      // GIF Signature

      out.writeString('GIF87a');

      //---------------------------------
      // Screen Descriptor

      out.writeShort(_width);
      out.writeShort(_height);

      out.writeByte(0x80); // 2bit
      out.writeByte(0);
      out.writeByte(0);

      //---------------------------------
      // Global Color Map

      // black
      out.writeByte(0x00);
      out.writeByte(0x00);
      out.writeByte(0x00);

      // white
      out.writeByte(0xff);
      out.writeByte(0xff);
      out.writeByte(0xff);

      //---------------------------------
      // Image Descriptor

      out.writeString(',');
      out.writeShort(0);
      out.writeShort(0);
      out.writeShort(_width);
      out.writeShort(_height);
      out.writeByte(0);

      //---------------------------------
      // Local Color Map

      //---------------------------------
      // Raster Data

      var lzwMinCodeSize = 2;
      var raster = getLZWRaster(lzwMinCodeSize);

      out.writeByte(lzwMinCodeSize);

      var offset = 0;

      while (raster.length - offset > 255) {
        out.writeByte(255);
        out.writeBytes(raster, offset, 255);
        offset += 255;
      }

      out.writeByte(raster.length - offset);
      out.writeBytes(raster, offset, raster.length - offset);
      out.writeByte(0x00);

      //---------------------------------
      // GIF Terminator
      out.writeString(';');
    };

    var bitOutputStream = function(out) {

      var _out = out;
      var _bitLength = 0;
      var _bitBuffer = 0;

      var _this = {};

      _this.write = function(data, length) {

        if ( (data >>> length) != 0) {
          throw 'length over';
        }

        while (_bitLength + length >= 8) {
          _out.writeByte(0xff & ( (data << _bitLength) | _bitBuffer) );
          length -= (8 - _bitLength);
          data >>>= (8 - _bitLength);
          _bitBuffer = 0;
          _bitLength = 0;
        }

        _bitBuffer = (data << _bitLength) | _bitBuffer;
        _bitLength = _bitLength + length;
      };

      _this.flush = function() {
        if (_bitLength > 0) {
          _out.writeByte(_bitBuffer);
        }
      };

      return _this;
    };

    var getLZWRaster = function(lzwMinCodeSize) {

      var clearCode = 1 << lzwMinCodeSize;
      var endCode = (1 << lzwMinCodeSize) + 1;
      var bitLength = lzwMinCodeSize + 1;

      // Setup LZWTable
      var table = lzwTable();

      for (var i = 0; i < clearCode; i += 1) {
        table.add(String.fromCharCode(i) );
      }
      table.add(String.fromCharCode(clearCode) );
      table.add(String.fromCharCode(endCode) );

      var byteOut = byteArrayOutputStream();
      var bitOut = bitOutputStream(byteOut);

      // clear code
      bitOut.write(clearCode, bitLength);

      var dataIndex = 0;

      var s = String.fromCharCode(_data[dataIndex]);
      dataIndex += 1;

      while (dataIndex < _data.length) {

        var c = String.fromCharCode(_data[dataIndex]);
        dataIndex += 1;

        if (table.contains(s + c) ) {

          s = s + c;

        } else {

          bitOut.write(table.indexOf(s), bitLength);

          if (table.size() < 0xfff) {

            if (table.size() == (1 << bitLength) ) {
              bitLength += 1;
            }

            table.add(s + c);
          }

          s = c;
        }
      }

      bitOut.write(table.indexOf(s), bitLength);

      // end code
      bitOut.write(endCode, bitLength);

      bitOut.flush();

      return byteOut.toByteArray();
    };

    var lzwTable = function() {

      var _map = {};
      var _size = 0;

      var _this = {};

      _this.add = function(key) {
        if (_this.contains(key) ) {
          throw 'dup key:' + key;
        }
        _map[key] = _size;
        _size += 1;
      };

      _this.size = function() {
        return _size;
      };

      _this.indexOf = function(key) {
        return _map[key];
      };

      _this.contains = function(key) {
        return typeof _map[key] != 'undefined';
      };

      return _this;
    };

    return _this;
  };

  var createDataURL = function(width, height, getPixel) {
    var gif = gifImage(width, height);
    for (var y = 0; y < height; y += 1) {
      for (var x = 0; x < width; x += 1) {
        gif.setPixel(x, y, getPixel(x, y) );
      }
    }

    var b = byteArrayOutputStream();
    gif.write(b);

    var base64 = base64EncodeOutputStream();
    var bytes = b.toByteArray();
    for (var i = 0; i < bytes.length; i += 1) {
      base64.writeByte(bytes[i]);
    }
    base64.flush();

    return 'data:image/gif;base64,' + base64;
  };

  //---------------------------------------------------------------------
  // returns qrcode function.

  return qrcode;
}();

// multibyte support
!function() {

  qrcode.stringToBytesFuncs['UTF-8'] = function(s) {
    // http://stackoverflow.com/questions/18729405/how-to-convert-utf8-string-to-byte-array
    function toUTF8Array(str) {
      var utf8 = [];
      for (var i=0; i < str.length; i++) {
        var charcode = str.charCodeAt(i);
        if (charcode < 0x80) utf8.push(charcode);
        else if (charcode < 0x800) {
          utf8.push(0xc0 | (charcode >> 6),
              0x80 | (charcode & 0x3f));
        }
        else if (charcode < 0xd800 || charcode >= 0xe000) {
          utf8.push(0xe0 | (charcode >> 12),
              0x80 | ((charcode>>6) & 0x3f),
              0x80 | (charcode & 0x3f));
        }
        // surrogate pair
        else {
          i++;
          // UTF-16 encodes 0x10000-0x10FFFF by
          // subtracting 0x10000 and splitting the
          // 20 bits of 0x0-0xFFFFF into two halves
          charcode = 0x10000 + (((charcode & 0x3ff)<<10)
            | (str.charCodeAt(i) & 0x3ff));
          utf8.push(0xf0 | (charcode >>18),
              0x80 | ((charcode>>12) & 0x3f),
              0x80 | ((charcode>>6) & 0x3f),
              0x80 | (charcode & 0x3f));
        }
      }
      return utf8;
    }
    return toUTF8Array(s);
  };

}();

;;

  // 把矩阵渲染到 canvas
  function drawQrToCanvas(text, px) {
    const q = qrcode(0, 'M');
    q.addData(text);
    q.make();
    const size = q.getModuleCount();
    const quiet = 4; // 静区
    const scale = Math.max(2, Math.floor(px / (size + quiet * 2)));
    const dim = (size + quiet * 2) * scale;
    const cv = document.createElement('canvas');
    cv.width = dim; cv.height = dim;
    const ctx = cv.getContext('2d');
    ctx.fillStyle = '#fff';
    ctx.fillRect(0, 0, dim, dim);
    ctx.fillStyle = '#000';
    for (let r = 0; r < size; r++) for (let c = 0; c < size; c++) {
      if (q.isDark(r, c)) ctx.fillRect((c + quiet) * scale, (r + quiet) * scale, scale, scale);
    }
    return cv;
  }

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
  // 地图页诊断信息（供控制台排查结构变化用）
  const MAP_STATE = { detected: false };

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
      cb.style.cssText = 'cursor:pointer;width:12px;height:12px;margin:0;padding:0;vertical-align:middle;display:block;margin:0 auto';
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
      th.style.cssText = 'width:22px!important;min-width:22px!important;max-width:22px!important;padding:0 1px!important;text-align:center';
      const all = document.createElement('input');
      all.type = 'checkbox';
      all.title = '全选本页';
      all.style.cssText = 'cursor:pointer;width:12px;height:12px;margin:0;padding:0;vertical-align:middle';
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
      td.style.cssText = 'width:22px!important;min-width:22px!important;max-width:22px!important;padding:0 1px!important;text-align:center;vertical-align:middle;line-height:1';
      const cb = document.createElement('input');
      cb.type = 'checkbox';
      cb.dataset.houseCode = info.code;
      cb.title = info.community + ' ' + info.price;
      cb.style.cssText = 'cursor:pointer;width:12px;height:12px;margin:0;padding:0;vertical-align:middle;display:block;margin:0 auto';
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

  // ---------- 悬浮工具栏（圆球 + 悬停/拖拽展开面板） ----------
  function renderToolbar() {
    if (document.getElementById('lbs-toolbar')) return;

    // 圆球状态和位置记忆（位置存在浏览器本地，刷新后仍在）
    const POS_KEY = 'lbs-toolbar-pos';
    const isTouch = window.matchMedia && window.matchMedia('(hover: none)').matches;
    let open = false;          // 面板是否展开
    let hideTimer = null;      // 鼠标移开后的收起延时（避免误触）
    let drag = null;           // 拖拽状态
    let suppressClick = false; // 拖拽刚结束时抑制一次点击

    const wrap = document.createElement('div');
    wrap.id = 'lbs-toolbar';
    wrap.style.cssText = 'position:fixed;right:24px;bottom:96px;z-index:99990;font-size:13px;color:#303133;font-family:inherit;user-select:none;-webkit-user-select:none';

    // 圆球：默认只显示一个「批量 分享」小圆球
    const ball = document.createElement('div');
    ball.id = 'lbs-ball';
    ball.style.cssText = [
      'width:64px', 'height:64px', 'border-radius:50%',
      'background:linear-gradient(135deg,#409eff,#337ecc)', 'color:#fff',
      'display:flex', 'flex-direction:column', 'align-items:center', 'justify-content:center',
      'gap:1px', 'font-size:12px', 'font-weight:600', 'line-height:1.2', 'text-align:center',
      'cursor:grab', 'box-shadow:0 4px 16px rgba(64,158,255,.45)',
      'border:2px solid rgba(255,255,255,.85)', 'box-sizing:border-box',
      'transition:transform .15s,box-shadow .15s'
    ].join(';');
    ball.innerHTML = '<span>批量</span><span>分享</span>';

    // 展开面板：外观与原来的悬浮栏一致
    const bar = document.createElement('div');
    bar.style.cssText = [
      'background:#fff', 'border:1px solid #e4e7ed', 'border-radius:10px',
      'box-shadow:0 6px 24px rgba(0,0,0,.14)', 'padding:10px 14px',
      'display:flex', 'flex-direction:column', 'gap:8px', 'align-items:stretch',
      'font-size:13px', 'min-width:150px', 'color:#303133', 'font-family:inherit',
      'position:absolute', 'display:none', 'cursor:default'
    ].join(';');
    const title = document.createElement('div');
    title.id = 'lbs-count';
    title.style.cssText = 'text-align:center;font-weight:600;color:#409eff';
    title.textContent = '已选 0 套';
    const mkBtn = (text, bg, onClick) => {
      const b = document.createElement('button');
      b.textContent = text;
      b.style.cssText = 'border:0;border-radius:6px;padding:7px 10px;cursor:pointer;font-size:13px;color:#fff;background:' + bg + ';width:100%';
      b.addEventListener('click', onClick);
      return b;
    };
    bar.appendChild(title);
    bar.appendChild(mkBtn('生成批量分享码（Link扫码）', '#409eff', onFlintQr));
    bar.appendChild(mkBtn('导出对比表（Excel）', '#67c23a', onExportExcel));
    bar.appendChild(mkBtn('全选本页', '#909399', () => {
      // 列表页有表头全选框；地图找房页是卡片列表，没有表头，改为按卡片全选
      const th = document.querySelectorAll('.' + CB_TH_CLS + ' input')[0];
      if (th) { th.click(); return; }
      const mapCards = findMapCards();
      if (!mapCards.length) { toast('未识别到房源列表'); return; }
      const allChecked = mapCards.every(c => {
        const cb = c.el.querySelector('.' + CB_CARD_CLS + ' input');
        return cb && cb.checked;
      });
      selectAllMapCards(!allChecked);
      toast(allChecked ? '已取消全选' : '已全选 ' + mapCards.length + ' 套');
    }));
    bar.appendChild(mkBtn('清空已选', '#f56c6c', () => {
      clearChecked();
      toast('已清空勾选');
    }));
    // 诊断按钮：链家前端结构变动时，用它把当前页面的结构信息复制出来，
    // 便于核对「复选框没出现」到底是没识别到房源，还是页面结构变了。
    bar.appendChild(mkBtn('复制页面结构（排查用）', '#909399', onCopyDiag));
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
      let top = b.top - ph - 6;
      if (top < 8) top = b.bottom + 6;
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
      ball.style.transform = 'scale(1.06)';
      ball.style.boxShadow = '0 4px 20px rgba(64,158,255,.7)';
    }
    function hidePanel() {
      if (!open) return;
      open = false;
      bar.style.display = 'none';
      ball.style.transform = '';
      ball.style.boxShadow = '0 4px 16px rgba(64,158,255,.45)';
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

  // ---------- 诊断：把当前页面的房源列表结构复制到剪贴板 ----------
  function onCopyDiag() {
    const out = [];
    const desc = function (el) {
      if (!el) return '(无)';
      let s = el.tagName;
      if (el.id) s += '#' + el.id;
      if (el.className && typeof el.className === 'string') {
        s += '.' + el.className.trim().split(/\s+/).slice(0, 3).join('.');
      }
      return s;
    };
    const chainOf = function (el, depth) {
      const a = [];
      let p = el;
      for (let k = 0; k < (depth || 5) && p; k++) { a.push(desc(p)); p = p.parentElement; }
      return a.join(' < ');
    };

    out.push('===== 基础 =====');
    out.push('URL: ' + location.href);
    out.push('是否地图页: ' + /\/search\/sale\/mapSearch/i.test(location.pathname + location.search));
    out.push('已注入: ' + document.querySelectorAll('.' + CB_CARD_CLS + ' input').length + ' 个');

    out.push('');
    out.push('===== 第1步：找房源编号节点 =====');
    const links = findHouseLinks(document);
    out.push('找到 ' + links.length + ' 个');
    const allA = document.querySelectorAll('a[href]');
    let aWithCode = 0;
    allA.forEach(function (a) {
      const h = a.getAttribute('href') || '';
      if (h.indexOf('housedelCode=') >= 0 || h.indexOf('/ershoufang/') >= 0) aWithCode++;
    });
    out.push('全页 a[href] 总数: ' + allA.length + '，其中带房源编号特征: ' + aWithCode);
    if (links.length) {
      out.push('样例:');
      links.slice(0, 3).forEach(function (x) {
        out.push('  code=' + x.code + ' 节点=' + desc(x.node) + ' 链=' + chainOf(x.node, 4));
      });
    }

    out.push('');
    out.push('===== 第2步：页面所有图片（房源图）=====');
    const imgs = Array.from(document.querySelectorAll('img')).filter(function (im) {
      const r = im.getBoundingClientRect();
      return r.width > 40 && r.height > 40;
    });
    out.push('可见大图 ' + imgs.length + ' 张');
    imgs.slice(0, 4).forEach(function (im) {
      out.push('  ' + im.tagName + ' src=' + (im.getAttribute('src') || '').slice(0, 80)
        + ' 链=' + chainOf(im, 5));
    });

    out.push('');
    out.push('===== 第3步：含单价(元/平)文本的容器 =====');
    let priceBoxes = [];
    document.querySelectorAll('div,li,section,article').forEach(function (el) {
      const t = el.textContent || '';
      if (/\d[\d.]*\s*元\s*\/\s*平/.test(t) && t.length < 400) priceBoxes.push(el);
    });
    out.push('找到 ' + priceBoxes.length + ' 个候选');
    priceBoxes.slice(0, 4).forEach(function (el) {
      out.push('  ' + desc(el) + ' 有图=' + !!el.querySelector('img')
        + ' 文本=' + (el.textContent || '').replace(/\s+/g, ' ').slice(0, 120));
    });

    out.push('');
    out.push('===== 第4步：最终识别结果 =====');
    const cards = findMapCards();
    out.push('卡片数: ' + cards.length);
    cards.slice(0, 2).forEach(function (c, i) {
      out.push('--- 卡片' + (i + 1) + ' code=' + c.code + ' noCode=' + !!c.noCode);
      out.push('  链: ' + chainOf(c.el, 5));
      out.push('  文本: ' + cardText(c.el).slice(0, 200));
    });

    const text = out.join('\n');
    console.log('[Link批量分享] 页面结构诊断:\n' + text);
    window.__lbsDiag = text;
    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(text).then(
        function () { toast('诊断信息已复制到剪贴板'); },
        function () { window.prompt('请手动复制下面的诊断信息：', text); }
      );
    } else {
      window.prompt('请手动复制下面的诊断信息：', text);
    }
  }

  function updateToolbarBadge() {
    const el = document.getElementById('lbs-count');
    if (el) el.textContent = '已选 ' + STATE.checkedMap.size + ' 套';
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
  // 机制（实测自火石物料页 houseInfo 的「分享至手机」）：
  //   1) POST /flint/appparams  提交房源批次 → 返回 reportCode（形如 Flint:SHARE:<hash>）
  //   2) 二维码内容 = https://huoshi.ke.com/app/daikanreport?daikanReport=<reportCode>
  //      该页会提示「请使用link或者A+打开」，Link APP 扫一扫即可打开多套房源的带看报告并自行分享。
  const FLINT_ORIGIN = 'https://flint.lianjia.com';
  const REPORT_HOST = 'https://huoshi.ke.com';

  // 城市信息：优先从 URL / DOM 标记取，取不到时用默认上海
  function getCityId() {
    const pats = [/[?&]cityId=(\d+)/, /[?&]city_id=(\d+)/, /\/(\d{4})\//];
    for (const p of pats) {
      const m = location.href.match(p);
      if (m) return m[1];
    }
    const sel = document.querySelector('[data-city-id],[data-cityid],[cityid]');
    if (sel) {
      const v = sel.getAttribute('data-city-id') || sel.getAttribute('data-cityid') || sel.getAttribute('cityid');
      if (v) return v;
    }
    // 全局变量兜底
    for (const k of ['cityId', 'CITY_ID', '__CITY_ID__', 'cityCode', 'g_cityId']) {
      try { if (window[k]) return String(window[k]); } catch (e) { /* 忽略 */ }
    }
    return '310000';
  }
  function getCityName() {
    const sel = document.querySelector('[data-city-name],[data-cityname]');
    if (sel) {
      const v = sel.getAttribute('data-city-name') || sel.getAttribute('data-cityname');
      if (v) return v;
    }
    for (const k of ['cityName', 'CITY_NAME', '__CITY_NAME__']) {
      try { if (window[k]) return String(window[k]); } catch (e) { /* 忽略 */ }
    }
    return '上海';
  }
  // 经纪人 UC ID：火石用它标识分享人
  function getAgentUcid() {
    for (const k of ['userid', 'userId', 'UCID', 'ucid', '__USERID__']) {
      try { if (window[k]) return String(window[k]); } catch (e) { /* 忽略 */ }
    }
    const m = document.cookie.match(/(?:userid|ucid|user_id)=([^;]+)/);
    return m ? m[1] : '';
  }
  // 跨域请求：flint.lianjia.com 与列表页不同域，用 GM_xmlhttpRequest 走用户脚本通道
  function gmRequest(method, url, bodyObj) {
    return new Promise((resolve, reject) => {
      if (typeof GM_xmlhttpRequest !== 'function') {
        reject(new Error('当前环境不支持跨域请求'));
        return;
      }
      GM_xmlhttpRequest({
        method: method,
        url: url,
        headers: { 'Content-Type': 'application/json' },
        data: bodyObj ? JSON.stringify(bodyObj) : undefined,
        anonymous: false,
        onload: function (res) {
          let j = null;
          try { j = JSON.parse(res.responseText); } catch (e) { j = null; }
          if (res.status >= 200 && res.status < 300) resolve(j);
          else reject(new Error((j && j.error_msg) || ('HTTP ' + res.status)));
        },
        onerror: function (res) {
          reject(new Error('网络请求失败：' + (res && res.status || 'error')));
        },
        ontimeout: function () {
          reject(new Error('请求超时'));
        },
        timeout: 20000,
      });
    });
  }
  // 跨域 GET 一个 JSON 接口（flint.lianjia.com 与列表页不同域）
  async function flintGet(path) {
    const url = FLINT_ORIGIN + path;
    try {
      return await gmRequest('GET', url);
    } catch (e) {
      // GM 不可用或跨域被拦时，尝试普通 fetch（部分环境允许）
      const r = await fetch(url, { credentials: 'include' });
      return await r.json();
    }
  }
  // 列表页 DOM 里没有小区 ID 与房间数，用火石批量接口补齐：
  // GET /flint/houselist?houseCodes=<逗号分隔> → 每套的 resblockId / roomCnt / frameImage
  async function enrichHouseMeta(codes) {
    const map = {};
    let j = null;
    try {
      j = await flintGet('/flint/houselist?houseCodes=' + encodeURIComponent(codes.join(',')));
    } catch (e) {
      toast('获取房源小区信息失败：' + (e && e.message || e));
    }
    const list = j && j.data;
    if (Array.isArray(list)) {
      for (const it of list) {
        if (!it || !it.houseCode) continue;
        map[String(it.houseCode)] = {
          resblockId: it.resblockId != null ? String(it.resblockId) : '',
          resblockName: it.resblockName || '',
          roomCnt: it.roomCnt || 0,
          floorDesc: it.floorDesc || '',
          floorTotal: it.floorTotal || 0,
          frameImage: it.frameImage || '',
          prospectsImage: [],
          titleImage: '',
          sellpoint: '',
        };
      }
    }
    // 逐套补实勘图/户型图/卖点（/flint/detail 单套查询）
    await Promise.all(codes.map(async (code) => {
      const meta = map[code];
      if (!meta) return;
      let d = null;
      try {
        const r = await flintGet('/flint/detail?houseData=' + code);
        d = r && r.data && (Array.isArray(r.data) ? r.data[0] : r.data);
      } catch (e) { /* 单套失败不影响整体 */ }
      if (!d) return;
      const prospects = Array.isArray(d.prospectsImage) ? d.prospectsImage : [];
      meta.prospectsImage = prospects;
      if (d.frameImage) meta.frameImage = d.frameImage;
      meta.titleImage = d.titleImage || prospects[0] || meta.frameImage;
      if (Array.isArray(d.comment) && d.comment[0]) meta.sellpoint = d.comment[0];
    }));
    // 回写到勾选缓存
    for (const code of codes) {
      const info = STATE.checkedMap.get(code);
      const meta = map[code];
      if (!info || !meta) continue;
      if (meta.resblockId) info.communityId = meta.resblockId;
      if (meta.roomCnt) info.rooms = meta.roomCnt;
      if (meta.frameImage) info.frameImg = meta.frameImage;
      if (meta.titleImage) info.titleImg = meta.titleImage;
      if (meta.prospectsImage && meta.prospectsImage.length) info.prospectsImage = meta.prospectsImage;
      if (meta.sellpoint) info.sellpoint = meta.sellpoint;
      if (meta.floorDesc) info.floorDesc = meta.floorDesc;
      if (meta.floorTotal) info.floorTotal = meta.floorTotal;
      if (meta.resblockName && !info.community) info.community = meta.resblockName;
    }
    return map;
  }
  async function fetchReportCode(codes) {
    // daikanList：每套房源的展示信息，服务端据此渲染报告卡片。
    // 字段与火石前端 appendCheckedHouse 保持一致：
    //   showImageList = 实勘图 prospectsImage（含封面），frameImage=户型图，titleImage=封面
    const daikanList = {};
    for (const code of codes) {
      const info = STATE.checkedMap.get(code);
      if (!info) continue;
      const prospects = info.prospectsImage || [];
      const frameImage = info.frameImg || info.coverImg || '';
      const titleImage = info.titleImg || prospects[0] || frameImage;
      daikanList[code] = {
        textfee: info.textfee || '',
        sellpoint: info.sellpoint || '',
        resblockId: info.communityId || '',
        showImageList: prospects.slice(),
        frameImage: frameImage,
        titleImage: titleImage,
      };
    }
    const payload = {
      baseInfo: {
        cityId: getCityId(),
        cityName: getCityName(),
        shareTime: new Date().toLocaleString('zh-CN', { hour12: false }),
        agentUcid: getAgentUcid(),
      },
      houseIdsOrder: codes.join(',').split(','),
      daikanList: daikanList,
      resblockList: {},
      checkTabs: ['deal', 'service', 'jiazhuang'],
      dealCountDesc: '',
      dealPrice: '',
      isHideDealInfo: false,
      communitiesInfo: {},
    };
    const j = await gmRequest('POST', FLINT_ORIGIN + '/flint/appparams', payload);
    const code = j && j.data;
    if (!code) throw new Error((j && j.error_msg) || '生成带看报告批次失败');
    return code;
  }
  function buildReportUrl(reportCode) {
    return REPORT_HOST + '/app/daikanreport?daikanReport=' + reportCode;
  }
  // 展示二维码弹窗。qr 可以是：
  //   - base64 data URI 字符串（来自火石官方「分享至手机」弹窗）
  //   - HTMLCanvasElement（旧版自绘）
  function showQrModal(qr, title, url, flintUrl) {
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

    const isImg = typeof qr === 'string';
    let imgEl = null, canvasEl = null;
    if (isImg) {
      imgEl = document.createElement('img');
      imgEl.src = qr;
      imgEl.style.cssText = 'width:260px;height:260px;border:1px solid #ebeef5;border-radius:8px;display:block';
      box.appendChild(imgEl);
    } else {
      canvasEl = qr;
      canvasEl.style.cssText = 'border:1px solid #ebeef5;border-radius:8px';
      box.appendChild(canvasEl);
    }

    const hint = document.createElement('div');
    hint.textContent = '使用 Link APP「扫一扫」识别，即可打开多套房源的带看报告并自行分享';
    hint.style.cssText = 'font-size:12px;color:#909399';
    box.appendChild(hint);
    const hint2 = document.createElement('div');
    hint2.textContent = '支持 Link、A+ 扫描';
    hint2.style.cssText = 'font-size:12px;color:#909399';
    box.appendChild(hint2);
    if (flintUrl) {
      // 展示火石物料页链接，便于核对逗号等参数格式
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
    if (url) {
      const copyBtn = mkB('复制链接', '#409eff', () => {
        const done = () => toast('链接已复制');
        if (typeof GM_setClipboard === 'function') { GM_setClipboard(url, 'text'); done(); }
        else navigator.clipboard.writeText(url).then(done, () => toast('复制失败，请手动复制'));
      });
      foot.appendChild(copyBtn);
    }
    foot.appendChild(mkB('下载二维码', '#67c23a', () => {
      const name = '批量分享码_' + new Date().toISOString().slice(0, 10).replace(/-/g, '') + '.png';
      const dl = (blob) => {
        if (!blob) { toast('导出失败'); return; }
        const u = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = u;
        a.download = name;
        document.body.appendChild(a);
        a.click();
        a.remove();
        setTimeout(() => URL.revokeObjectURL(u), 4000);
      };
      if (isImg) {
        // 官方二维码已是 PNG，直接另存
        const a = document.createElement('a');
        a.href = qr;
        a.download = name;
        document.body.appendChild(a);
        a.click();
        a.remove();
      } else {
        canvasEl.toBlob(dl, 'image/png');
      }
    }));
    if (flintUrl) {
      foot.appendChild(mkB('打开火石物料页', '#e6a23c', () => {
        window.open(flintUrl, '_blank', 'noopener');
      }));
    }
    foot.appendChild(mkB('清除已选', '#f56c6c', () => {
      clearChecked();
      mask.remove();
    }));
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
      showQrModal(res.img, '批量分享码（' + codes.length + ' 套）', res.url || '', flintUrl);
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
