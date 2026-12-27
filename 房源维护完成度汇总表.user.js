// ==UserScript==
// @name         房源维护完成度汇总表
// @namespace    https://house.link.lianjia.com/
// @version      5.4.2
// @author       有你真好
// @description  房源维护度看板：按当前页面显示的房源列表采集并无上限自动翻页，重新采集前询问是否保存当前看板，带「还在拉取数据，请勿动」悬浮提示，支持一步到优/良房筛选与导出内置全量数据的独立HTML看板；内置Markdown使用说明，所有看板/报告标题附版本号、作者与脚本生成时间
// @match        https://house.link.lianjia.com/search/sale/default/gdiv_mt*
// @run-at       document-idle
// @grant        none
// @updateURL    https://cdn.jsdelivr.net/gh/m16yjq/script@main/房源维护完成度汇总表.user.js
// @downloadURL  https://cdn.jsdelivr.net/gh/m16yjq/script@main/房源维护完成度汇总表.user.js
// ==/UserScript==

(function () {
  'use strict';

  /* ================= 基础工具 ================= */
  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  const clean = (s) => String(s == null ? '' : s).replace(/\s+/g, ' ').trim();
  const esc = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, (c) => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
  }[c]));

  const SCRIPT_VERSION = '5.4.2';
  const SCRIPT_AUTHOR = '有你真好';
  const SCRIPT_UPDATED = '2026年12月27日 16:35';
  // 所有看板/报告标题统一附：版本号 · 作者 · 脚本生成时的固定更新时间（年月日时分）
  // 采集/导出时间另外以「采集于」显示，按每次采集的当前时间刷新，两者互不混淆
  const metaLine = () => `v${SCRIPT_VERSION} · 作者：${SCRIPT_AUTHOR} · 更新于 ${SCRIPT_UPDATED}`;
  const USAGE_ICON = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAABYAAAAWCAYAAADEtGw7AAADNElEQVR4AbSUSWiTURDHZ977TE2qdavUtrQFixUlFUQRrQjSiwcFQW+KoBdFQfTgviGo4AKCigsuF/WmHvTghiAetLfWirVim2pLVLrbxjRN8t6M81nSNP1SAoIf8zLzZv7v97285VPwn56JwFgEkF/mOKuqtb6/UelvJ5SOX0RFx5QeXqucL/Md51QJQLnMKysjWxJLAUrL/P5zm0A9v0+0+RrZit1kfVuYcA/ZvFtk510mPrpAOc+qHGelwH3SMswDDgDMKQsELh2fU7xzz/SCQCkzaBmCY5oPGJaQxRtMC5cSPyh2nOVSzjAPWESbthcWrl+2qFpNGhjIEI/vzGCCA8xFFcx7x9c84PmIW2uDQa1fvQJMJsfrPf0SgQcZascXPOAqxCpfSwtgNDqqNRL1AkKXtITEY81dohnAU8bm3NgDZkvgtLW5tb/Nym8YMXFS6eb9SjdKHCfJpcyNfwL2p/op7wHXAzT0kOyYKNxBPYB0E3WoTsGudsQrLaAywM2ouR7hscgzzAMOIezbi6rpjtJD91DHTisdeqrxOhPULmY6FATKdwe5L/2sFJ8AbghbezaDKh1XIy5tP4x5V0dm9UWyNWfZ1jwntaGYYNkV4INniCpLmDWL/LXSZgfik49M6wcBQpLKMA9YqhQB6O0CaOwGeF+eh4kVs2bWBCsrfX4ERBF0oOILCI9kptv6AMKSct8lLm3ZwOkqgJJnVtG0goKAIHFk6aER0WoLd+WUyxzGytNxLjCi1v7JxBpjsdFRjkSo5fqJn8hygTkej0f6u3uGY3IL3aOXFJKcZWsRPX9fSqOWC0zDyWT7y2j05YPo0K8XqOwTpSMPERuixrQKxT0c4ryWCwyy3f1h5Jt3gRtvI8avIn5oQjjyaWTT/h0sc8krys9fd6SifPEFhXlHiRbJd3jtbAB3qaWc3VT2dDorH4FAqd9fvYC5YC6RXsI8da6lNYUAU9Mqb5QTLAITiUR6Yp2dDETwGwH6FHbIpZA99AJTGRmXCrN7AQyG4/HbpxKJpqtKm8NaN31FPP8dQErZx7jZnGARmZAxb58aU32S7KRnxgRbjXkjeffkictufwAAAP//GGaOAgAAAAZJREFUAwDIQTM8r8dTxwAAAABJRU5ErkJggg==';

  // 内置 Markdown 使用说明（%META% 会在弹出时替换为当前版本、作者与脚本更新时间）
  const USAGE_MD = [
    '# 房源维护度看板 · 使用说明',
    '%META%',
    '',
    '## 功能一览',
    '- **一次采全**：按你当前在网页选好的房源列表自动翻页拉全量数据，无页数上限；采集时大字提示「还在拉取数据，请勿动」。',
    '- **维护明细**：读取每套房源的维护分与未完成任务（含子项），点行即在下方展开；房源编号可直达详情页。',
    '- **目标管理**：按 71% / 51% 判定优房、良房，浅绿标「差一步到优房」、浅黄标「差一步到良房」，并可一键筛选。',
    '- **留存方便**：一键导出全部数据内置的离线 HTML 看板，或导出 Excel(CSV)、复制表格。',
    '',
    '## 一、适用页面与安装',
    '- 适用页面：`https://house.link.lianjia.com/search/sale/default/gdiv_mt`（需先登录链家 LINK）。',
    '- 安装 / 更新：在脚本猫中新建脚本粘贴本文件全部内容并启用；已安装的可通过脚本头的更新链接直接升级。',
    '',
    '## 二、快速开始',
    '1. 登录链家 LINK，打开上面的房源列表页。',
    '2. 在网页上自己选好要显示的房源筛选条件（脚本**不会**替你切换「本组维护房」等筛选项）。',
    '3. 点右下角蓝色悬浮按钮「房源维护度看板」打开看板（按钮和面板标题栏都可按住拖动）。',
    '4. 点右上角「采集」开始。「自动翻页采集全部」默认勾选，会按当前列表一直翻到最后一页，不受页数限制。',
    '5. 采集期间页面上方会显示大号蓝色提示「还在拉取数据，请勿动」，**请保持页面不动**，采完自动消失。',
    '',
    '## 三、重新采集前的保存询问',
    '看板里已有数据时再点「采集」，会先弹出「当前看板有数据需要保存么？」：',
    '- **需要，先导出HTML看板**：先导出离线 HTML 看板留存，再清空当前数据按网页现有列表重采。',
    '- **不需要，直接清空并重采**：不保存，直接清空重采。',
    '- **取消**（点空白处或按 Esc）：保留当前数据，不采集。',
    '',
    '## 四、看板怎么看',
    '- 12 列与网页端一致：楼盘名称、户型、面积、总价、单价、楼层、朝向、15天带看、评分、维护完成度、挂牌、维护人。',
    '- 点击任意表头可排序；默认按维护完成度从低到高排，方便先处理差的房源。',
    '- **点任意一行**，下方「未完成任务明细」显示该房源的维护分、还有几项没完成，以及每项得分和未完成的子项。',
    '- 楼盘名称下方和明细标题里的**房源编号都可点击**，新标签页打开该房源详情页。',
    '',
    '## 五、目标分档与颜色（我们的目标：全优房 / 良房）',
    '- **优房**：维护度 ≥ 71%（超过 70%）；**良房**：51% – 70%（超过 50%）；≤ 50% 为待提升。',
    '- **浅绿色整行 + 「差一步到优房」**：66% – 70%，距优房只差 1~5 个百分点。',
    '- **浅黄色整行 + 「差一步到良房」**：46% – 50%，距良房只差 1~5 个百分点。',
    '- 筛选栏实时显示「当前 X 套 · 优房 Y · 良房 Z · 冲优 N · 冲良 M」。',
    '',
    '## 六、筛选与导出',
    '- 可按等级、维护人、「一步到优房 / 一步到良房 / 两者」、关键词筛选，还可勾选「只看有未完成任务」，各项可叠加。',
    '- **导出看板(HTML)**：生成独立离线 HTML 文件，**全部采集数据内置**，无需登录联网即可打开，支持排序、筛选、点行看明细、导出 CSV、打印/存 PDF，适合存档或发给同事。',
    '- **导出 Excel(CSV)** / **复制表格**：按当前筛选结果导出，CSV 带 UTF-8 BOM，Excel 直接打开不乱码。',
    '- **检查页面**：采集结果不对时点它，把弹出的诊断信息发给作者核对。',
    '',
    '## 七、注意事项',
    '- 数据按房源编号缓存于当前页面会话，刷新或关闭网页会清空；需要长期留存请点「导出看板(HTML)」。',
    '- 采集时不要手动翻页或点击页面上的筛选、排序，以免打断自动翻页。'
  ].join('\n');

  let usageBox = null;
  let usagePinned = false;
  let usageHideTimer = null;

  // 轻量 Markdown 渲染（标题、列表、粗体、行内代码），不依赖外部库
  function renderMD(md) {
    const inline = (s) => esc(s)
      .replace(/`([^`]+)`/g, '<code>$1</code>')
      .replace(/\*\*([^*]+)\*\*/g, '<b>$1</b>');
    const out = [];
    let list = null;
    const flush = () => { if (list) { out.push('</' + list + '>'); list = null; } };
    for (const raw of String(md || '').split(/\r?\n/)) {
      const line = raw.trimEnd();
      if (!line.trim()) { flush(); continue; }
      let m;
      if ((m = line.match(/^(#{1,4})\s+(.*)$/))) {
        flush();
        out.push(`<h${m[1].length}>${inline(m[2])}</h${m[1].length}>`);
      } else if ((m = line.match(/^[-*]\s+(.*)$/))) {
        if (list !== 'ul') { flush(); out.push('<ul>'); list = 'ul'; }
        out.push(`<li>${inline(m[1])}</li>`);
      } else if ((m = line.match(/^\d+[.)]\s+(.*)$/))) {
        if (list !== 'ol') { flush(); out.push('<ol>'); list = 'ol'; }
        out.push(`<li>${inline(m[1])}</li>`);
      } else {
        flush();
        out.push(`<p>${inline(line)}</p>`);
      }
    }
    flush();
    return out.join('');
  }
  function openUsage() {
    if (usageHideTimer) { clearTimeout(usageHideTimer); usageHideTimer = null; }
    if (!usageBox) return;
    const body = usageBox.querySelector('.hz-u-body');
    if (body) body.innerHTML = renderMD(USAGE_MD.replace('%META%', metaLine()));
    usageBox.style.display = 'block';
  }
  function scheduleCloseUsage() {
    if (usageHideTimer) clearTimeout(usageHideTimer);
    usageHideTimer = setTimeout(() => {
      if (!usagePinned && usageBox) usageBox.style.display = 'none';
    }, 250);
  }
  function closeUsage() {
    usagePinned = false;
    if (usageHideTimer) { clearTimeout(usageHideTimer); usageHideTimer = null; }
    if (usageBox) usageBox.style.display = 'none';
  }

  const houseUrl = (code) => 'https://house.link.lianjia.com/housedel/view?housedelCode=' + encodeURIComponent(code);

  let rowsData = [];
  let collecting = false;
  let panel = null;
  let statusEl = null;
  let selectedIdx = null;
  let sortKey = 'pct';
  let sortDesc = false;
  let autoPageOn = true;
  let onlyUndone = false;
  let inferredCount = 0;
  let collectedAt = '';
  let apiSample = '';
  let apiSampleOk = false;
  let apiOkTotal = 0;
  // 每套房源的「数据库」：按房源编号缓存维护分、未完成任务及接口原始返回
  const houseDB = new Map();
  const rawCache = new Map();
  let firstRawSample = '';
  let busyMask = null;
  let busyTimer = null;
  let busyStartedAt = 0;
  let saveAsk = null;
  let switching = false;

  function setStatus(msg) {
    if (statusEl) statusEl.textContent = msg;
    const bLine = busyMask && busyMask.querySelector('#hz-busy-line');
    if (bLine) bLine.textContent = msg;
  }
  function updateBusyHead(page, count) {
    if (!busyMask) return;
    const pEl = busyMask.querySelector('#hz-busy-page');
    const cEl = busyMask.querySelector('#hz-busy-count');
    if (pEl) pEl.textContent = String(page);
    if (cEl) cEl.textContent = String(count);
  }
  function showBusy() {
    if (!busyMask) return;
    busyMask.style.display = 'flex';
    busyStartedAt = Date.now();
    const spent = busyMask.querySelector('#hz-busy-spent');
    if (spent) spent.textContent = '0 分 00 秒';
    if (busyTimer) clearInterval(busyTimer);
    busyTimer = setInterval(() => {
      const s = Math.floor((Date.now() - busyStartedAt) / 1000);
      if (spent) spent.textContent = `${Math.floor(s / 60)} 分 ${String(s % 60).padStart(2, '0')} 秒`;
    }, 1000);
  }
  function hideBusy() {
    if (busyTimer) { clearInterval(busyTimer); busyTimer = null; }
    if (busyMask) busyMask.style.display = 'none';
  }
  function isVisible(el) {
    if (!el) return false;
    const s = getComputedStyle(el);
    const r = el.getBoundingClientRect();
    return s.display !== 'none' && s.visibility !== 'hidden' &&
      parseFloat(s.opacity || '1') > 0 && r.width > 0 && r.height > 0;
  }

  /* 不改动页面筛选：用户自己选好列表后，点采集即按当前显示的列表采集 */

  /* ================= 2. 定位每行房源及等级标记 ================= */
  function findRowFor(el) {
    const looksLikeRow = (node) => {
      const cls = typeof node.className === 'string' ? node.className : '';
      const textLen = clean(node.textContent).length;
      if (textLen < 15 || textLen > 1600) return false;
      const houseLinks = [...node.querySelectorAll('a[href]')].filter((a) => /\d{6,}/.test(a.href));
      if (houseLinks.length >= 1 && houseLinks.length <= 3) return true;
      if (node.hasAttribute('data-house-id') || node.hasAttribute('data-houseid') || node.hasAttribute('data-row-key')) return true;
      if (node.tagName === 'TR' && /ked-table-row/.test(cls)) return true;
      if (node.tagName === 'LI' && /item|row|card|house/i.test(cls)) return true;
      if (/list-item|house-item|house-card|row-item|result-item|search-item/.test(cls)) return true;
      return false;
    };
    let cur = el;
    for (let i = 0; i < 15 && cur && cur !== document.body; i++) {
      cur = cur.parentElement;
      if (!cur) break;
      if (looksLikeRow(cur)) return cur;
    }
    return null;
  }

  function findBadgeEntries() {
    const map = new Map();
    const consider = (el) => {
      if (!el || !el.isConnected) return;
      const t = clean(el.textContent);
      const cls = typeof el.className === 'string' ? el.className : '';
      const bound = el.hasAttribute('data-tooltip') || el.hasAttribute('data-tip') ||
        el.hasAttribute('data-content') || /tooltip|tip/i.test(cls);
      if (bound) {
        if (!/[优良中差]/.test(t) || t.length > 12) return;
      } else {
        if (!/^[优良中差]$/.test(t) && !/^\d{1,3}(?:\.\d+)?%?\s*[优良中差]$/.test(t)) return;
      }
      const row = findRowFor(el);
      if (!row) return;
      const weight = bound ? 2 : 1;
      const old = map.get(row);
      if (!old || weight > old.weight) map.set(row, { row, badge: el, weight });
    };
    // 最高优先级：维护度单元格里的等级标记（本页面的准确结构）
    document.querySelectorAll('tr.ked-table-row .reconfig-maintainPercentage .re-margin, .reconfig-maintainPercentage .re-margin').forEach((el) => {
      const row = findRowFor(el);
      if (row) map.set(row, { row, badge: el, weight: 3 });
    });
    document.querySelectorAll('[data-tooltip],[data-tip],[data-content],[class*="tooltip"],[class*="tip"]').forEach((el) => {
      if (/\bked-tooltip\b/.test(typeof el.className === 'string' ? el.className : '')) return;
      if (el.querySelector('.ked-tooltip-inner')) return;
      consider(el);
    });
    document.querySelectorAll('body *').forEach((el) => {
      if (el.children.length === 0) consider(el);
    });
    return [...map.values()].map((x) => ({ row: x.row, badge: x.badge }));
  }

  /* ================= 3. 按黑底悬浮框结构读取内容 =================
     实际路径形如 /html/body/div[16]/div/div/div/div[2]/div/p/strong，
     div[16] 的数字会随页面变化，因此按「body 直属 div 内 p > strong 含『当前房源维护分X分』」定位 */
  function contentBoxFromStrong(strong) {
    let el = strong.parentElement;
    while (el && el !== document.body) {
      const t = clean(el.textContent);
      if (/维护分/.test(t) && (/维护任务未完成/.test(t) || el.querySelector('li'))) return el;
      el = el.parentElement;
    }
    return null;
  }

  function getXPath(el) {
    const parts = [];
    let cur = el;
    while (cur && cur !== document.documentElement && cur.nodeType === 1) {
      const parent = cur.parentElement;
      let idx = 1;
      if (parent) idx = [...parent.children].indexOf(cur) + 1;
      parts.unshift(cur.tagName.toLowerCase() + '[' + idx + ']');
      cur = parent;
    }
    return cur ? (cur.tagName.toLowerCase() + '/' + parts.join('/')) : parts.join('/');
  }

  function findPortalTips() {
    const list = [];
    for (const child of document.body.children) {
      if (child.tagName !== 'DIV') continue;
      const cls = typeof child.className === 'string' ? child.className : '';
      const strongs = [...child.querySelectorAll('p > strong')]
        .filter((s) => /维护分\s*\d+(?:\.\d+)?\s*分/.test(clean(s.textContent)));
      for (const s of strongs) {
        const box = contentBoxFromStrong(s);
        if (box) list.push({
          root: child, box, strong: s,
          left: parseFloat(child.style.left), top: parseFloat(child.style.top),
          halfWidth: (child.offsetWidth || 300) / 2,
          visible: !/ked-tooltip-hidden/.test(cls) && isVisible(box)
        });
      }
    }
    return list;
  }

  // 悬浮框的位置由等级标记坐标算出，按距离一对一匹配，避免串行悬浮时错配
  function tipMatchScore(tip, rect) {
    if (isNaN(tip.left) || isNaN(tip.top)) return Infinity;
    const bx = rect.left + rect.width / 2;
    const tipCx = tip.left + tip.halfWidth;
    const dx = Math.abs(tipCx - bx);
    const dy = Math.min(
      Math.abs(tip.top - (rect.bottom + window.scrollY)),
      Math.abs(tip.top - (rect.bottom + window.scrollY + 16)),
      Math.abs(tip.top - rect.bottom)
    );
    if (dx > 260 || dy > 140) return Infinity;
    return dx + dy * 2;
  }

  function matchTipsToEntries(entries, tips, usedBoxes) {
    const pairs = [];
    entries.forEach((e, ei) => {
      const rect = e.badge.getBoundingClientRect();
      tips.forEach((t, ti) => {
        if (usedBoxes && usedBoxes.has(t.box)) return;
        const d = tipMatchScore(t, rect);
        if (d < Infinity) pairs.push({ ei, ti, d });
      });
    });
    pairs.sort((a, b) => a.d - b.d);
    const usedE = new Set(), usedT = new Set();
    const map = new Map();
    for (const p of pairs) {
      if (usedE.has(p.ei) || usedT.has(p.ti)) continue;
      usedE.add(p.ei); usedT.add(p.ti);
      map.set(p.ei, tips[p.ti]);
    }
    return map;
  }

  function tipToResult(hit) {
    return hit ? { text: clean(hit.box.innerText || hit.box.textContent), node: hit.box } : { text: '', node: null };
  }

  // 仅用于预渲染悬浮框缺失的少数行：短等待 + 严格坐标校验，防止抓到相邻行的框
  async function readTooltip(trigger, usedBoxes) {
    for (const attr of ['data-tooltip', 'data-tip', 'data-content']) {
      const v = trigger.getAttribute(attr);
      if (v && /维护分|任务/.test(v)) return { text: clean(v.replace(/<[^>]+>/g, ' ')), node: null };
    }
    const rect = trigger.getBoundingClientRect();
    const opts = {
      bubbles: true, cancelable: true, view: window,
      clientX: rect.left + rect.width / 2, clientY: rect.top + rect.height / 2
    };
    const fire = (n) => { try { trigger.dispatchEvent(new MouseEvent(n, opts)); } catch (e) {} };
    const firePointer = (n) => {
      try { trigger.dispatchEvent(new PointerEvent(n, Object.assign({}, opts, { pointerType: 'mouse' }))); } catch (e) {}
    };
    document.querySelectorAll('.ked-tooltip:not(.ked-tooltip-hidden)').forEach((t) => t.classList.add('ked-tooltip-hidden'));
    const before = new Set(document.body.children);

    fire('mouseenter');
    fire('mouseover');
    firePointer('pointerenter');

    let hit = null;
    for (let i = 0; i < 4; i++) {
      const all = findPortalTips().filter((x) => (!usedBoxes || !usedBoxes.has(x.box)));
      hit = matchTipsToEntries([{ badge: trigger }], all, usedBoxes).get(0) || null;
      if (hit && (hit.visible || !before.has(hit.root))) break;
      await sleep(25);
    }
    if (!hit) {
      for (const child of document.body.children) {
        if (before.has(child)) continue;
        const s = [...child.querySelectorAll('p > strong')].find((n) => /维护分\s*\d/.test(clean(n.textContent)));
        const box = s ? contentBoxFromStrong(s) : null;
        if (box) { hit = { box }; break; }
      }
    }
    const result = tipToResult(hit);
    fire('mouseleave');
    fire('mouseout');
    firePointer('pointerleave');
    return result;
  }

  /* ================= 4. 解析任务明细 ================= */
  function parseTask(raw) {
    const t = clean(raw).replace(/^\d+\s*[\.、\)]\s*/, '');
    if (!t) return null;
    const m = t.match(/^(.*?)\s*(\d+(?:\.\d+)?)\s*分\s*\/\s*(\d+(?:\.\d+)?)\s*分/);
    if (m) return { name: clean(m[1]), got: parseFloat(m[2]), max: parseFloat(m[3]), text: t };
    return { name: t, got: null, max: null, text: t };
  }

  // 从一段文本里找出所有「任务名 X分/Y分」，兼容一行多个任务、JSON 里的「任务名: X/Y」
  function parseTasksFromText(text) {
    const plain = clean(text).replace(/<[^>]+>/g, ' ');
    const t = ' ' + plain;
    const tasks = [];
    const re = /(\d+(?:\.\d+)?)\s*分\s*\/\s*(\d+(?:\.\d+)?)\s*分/g;
    let last = 0, m;
    while ((m = re.exec(t)) !== null) {
      const name = clean(t.slice(last, m.index))
        .replace(/^.*?(?:当前仍有\s*\d+\s*个维护任务未完成|[；;。])/, '')
        .trim()
        .replace(/^\d+\s*[\.、\)]\s*/, '')
        .trim()
        .slice(-40);
      const got = parseFloat(m[1]), max = parseFloat(m[2]);
      if (name && max > 0 && !tasks.some((x) => x.name === name)) {
        tasks.push({ name, got, max, text: `${name} ${got}分/${max}分` });
      }
      last = re.lastIndex;
    }
    // 兼容不带「分」字的 X/Y 形式（如 JSON 中 "备件":"10/12"）
    if (!tasks.length) {
      const re2 = /([\u4e00-\u9fa5A-Za-z][^\d\/，,；;：:"'{}]{0,20})\s*[:：]?\s*(\d+(?:\.\d+)?)\s*\/\s*(\d+(?:\.\d+)?)(?![\d\/])/g;
      let m2;
      while ((m2 = re2.exec(' ' + plain)) !== null) {
        const name = clean(m2[1]).replace(/^\d+\s*[\.、\)]\s*/, '').slice(-40);
        const got = parseFloat(m2[2]), max = parseFloat(m2[3]);
        if (name && max > 0 && got <= max && !tasks.some((x) => x.name === name)) {
          tasks.push({ name, got, max, text: `${name} ${got}分/${max}分` });
        }
      }
    }
    return tasks;
  }

  function parseTipText(text, node) {
    const t = clean(text);
    const scoreM = t.match(/维护分\s*(\d+(?:\.\d+)?)\s*分/);
    const cntM = t.match(/仍有\s*(\d+)\s*个维护任务未完成/);
    const tasks = [];
    if (node && node.querySelectorAll) {
      node.querySelectorAll('li').forEach((li) => {
        const p = parseTask(li.textContent);
        if (p) tasks.push(p);
      });
    }
    if (!tasks.length) tasks.push(...parseTasksFromText(t));
    return {
      maintainScore: scoreM ? parseFloat(scoreM[1]) : null,
      unfinished: cntM ? parseInt(cntM[1], 10) : (tasks.length || null),
      tasks
    };
  }

  /* ================= 4b. 直连维护分接口（无需悬浮，速度与准确率兼顾） ================= */
  const LAYER_API = 'https://house.link.lianjia.com/layer/queryLayerScoreInfo?housedelCode=';
  const numOf = (v) => {
    if (typeof v === 'number' && isFinite(v)) return v;
    const m = String(v == null ? '' : v).match(/-?\d+(?:\.\d+)?/);
    return m ? parseFloat(m[0]) : null;
  };

  // 精确解析 queryLayerScoreInfo 的真实结构：
  // data.layerResult.scoreDetailList[] = { eventDesc, score, totalScore, nextDetail[] }
  function parseLayerResult(payload) {
    const root = payload && payload.data && payload.data.layerResult;
    if (!root || !Array.isArray(root.scoreDetailList)) return null;
    const total = numOf(root.totalScore);
    const items = [];
    root.scoreDetailList.forEach((it) => {
      if (!it) return;
      const got = numOf(it.score), max = numOf(it.totalScore);
      if (got === null || max === null || got >= max) return; // 只保留未完成任务
      const name = clean(it.eventDesc || it.event || '');
      const subs = Array.isArray(it.nextDetail)
        ? it.nextDetail.filter((s) => {
            const g = numOf(s && s.score), m = numOf(s && s.totalScore);
            return g !== null && m !== null && g < m;
          }).map((s) => {
            const g = numOf(s.score), m = numOf(s.totalScore);
            const sn = clean(s.eventDesc || s.event || '');
            return { name: sn, got: g, max: m, text: `${sn} ${g}分/${m}分` };
          })
        : [];
      items.push({ name, got, max, text: `${name} ${got}分/${max}分`, subs });
    });
    const text = `当前房源维护分${total}分 当前仍有${items.length}个维护任务未完成 ` +
      items.map((t, i) => `${i + 1}. ${t.text}`).join(' ');
    return {
      maintainScore: total,
      unfinished: items.length,
      tasks: items,
      text,
      level: clean(root.levelDetail || '')
    };
  }

  // 兼容 JSON 结构、HTML 片段与纯文本
  function parseApiPayload(payload) {
    if (payload == null) return null;
    const exact = parseLayerResult(payload);
    if (exact) return exact;
    if (typeof payload === 'string') {
      const plain = clean(payload.replace(/<[^>]+>/g, ' '));
      if (/维护分|维护任务|分\s*\/|\d\s*\/\s*\d/.test(plain)) {
        const r = parseTipText(plain);
        if (r.maintainScore !== null || r.tasks.length) return Object.assign(r, { text: plain });
      }
      return null;
    }
    const strings = [];
    const walkStrings = (v, d) => {
      if (d > 8 || v == null) return;
      if (typeof v === 'string') strings.push(v);
      else if (Array.isArray(v)) v.forEach((x) => walkStrings(x, d + 1));
      else if (typeof v === 'object') Object.keys(v).forEach((k) => {
        if (!Array.isArray(v) && d <= 4 && /[\u4e00-\u9fa5]/.test(k)) strings.push(k);
        walkStrings(v[k], d + 1);
      });
    };
    walkStrings(payload, 0);
    const plainAll = strings.map((s) => /<[^>]+>/.test(s) ? s.replace(/<[^>]+>/g, ' ') : s).join('\n');
    const fromText = parseTipText(plainAll);

    const out = {
      maintainScore: fromText.maintainScore,
      unfinished: fromText.unfinished,
      tasks: fromText.tasks,
      text: ''
    };

    const scoreHits = [];
    const collectHits = (obj, re, arr, d) => {
      if (d > 6 || !obj || typeof obj !== 'object') return;
      for (const k of Object.keys(obj)) {
        const v = obj[k];
        if (v && typeof v === 'object') collectHits(v, re, arr, d + 1);
        else if (re.test(k)) arr.push({ k, v, d });
      }
    };
    collectHits(payload, /(maintain|layer|house)?score|维护分|总分|得分/i, scoreHits, 0);
    if (out.maintainScore === null && scoreHits.length) {
      const hit = scoreHits.find((h) => /maintain|layer|维护分/i.test(h.k)) ||
        scoreHits.filter((h) => h.d <= 3).sort((a, b) => a.d - b.d)[0] || scoreHits[0];
      out.maintainScore = numOf(hit.v);
    }
    const cntHits = [];
    collectHits(payload, /unfinish|undone|uncomplete|remain|notfinish|未完成|任务数|taskcount/i, cntHits, 0);
    if (out.unfinished === null && cntHits.length) {
      const hit = cntHits.find((h) => /unfinish|undone|未完成|notfinish/i.test(h.k));
      const n = numOf((hit || cntHits[0]).v);
      if (n !== null && n >= 0 && n <= 100) out.unfinished = Math.round(n);
    }

    // 从对象数组里提取「任务名 + 得分/满分」
    const arrs = [];
    const collectArrs = (v, d) => {
      if (d > 6 || v == null || typeof v !== 'object') return;
      if (Array.isArray(v)) {
        if (v.length && v.some((x) => x && typeof x === 'object' && !Array.isArray(x))) arrs.push(v);
        v.forEach((x) => collectArrs(x, d + 1));
      } else Object.keys(v).forEach((k) => collectArrs(v[k], d + 1));
    };
    collectArrs(payload, 0);
    const structTasks = [];
    arrs.forEach((arr) => {
      arr.forEach((it) => {
        if (!it || typeof it !== 'object' || Array.isArray(it)) return;
        const keys = Object.keys(it);
        const nameKey = keys.find((k) => /name|title|task|label|item|type|任务|名称/i.test(k) &&
          typeof it[k] === 'string' && clean(it[k]));
        if (!nameKey) return;
        const name = clean(it[nameKey]);
        const nums = keys.filter((k) => k !== nameKey).map((k) => ({ k, v: it[k] }))
          .filter((x) => typeof x.v === 'number' || /^\d+(?:\.\d+)?$/.test(clean(x.v)));
        if (nums.length < 2) return;
        const gotItem = nums.find((x) => /got|score|current|earned|finish|actual|have|得分|已得/i.test(x.k));
        const maxItem = nums.find((x) => /max|total|full|target|limit|standard|满分|总分/i.test(x.k));
        const got = numOf((gotItem || nums[0]).v);
        const max = numOf((maxItem || nums[nums.length - 1]).v);
        if (got === null || max === null || max <= 0) return;
        if (!structTasks.some((t) => t.name === name)) {
          structTasks.push({ name, got, max, text: `${name} ${got}分/${max}分` });
        }
      });
    });
    if (!out.tasks.length && structTasks.length) out.tasks = structTasks;
    if (out.unfinished === null && out.tasks.length) out.unfinished = out.tasks.length;
    if (out.maintainScore === null || out.unfinished !== null || out.tasks.length) {
      out.text = (out.maintainScore !== null ? `当前房源维护分${out.maintainScore}分 ` : '') +
        (out.unfinished !== null ? `当前仍有${out.unfinished}个维护任务未完成 ` : '') +
        out.tasks.map((t, i) => `${i + 1}. ${t.text}`).join(' ') || plainAll.slice(0, 400);
    }
    return (out.maintainScore !== null || out.tasks.length || out.unfinished !== null) ? out : null;
  }

  async function fetchLayerInfo(code) {
    if (!code) return null;
    try {
      const resp = await fetch(LAYER_API + encodeURIComponent(code), {
        method: 'GET',
        credentials: 'include',
        headers: { 'accept': 'application/json', 'x-requested-with': 'XMLHttpRequest' }
      });
      if (!resp.ok) return null;
      const raw = await resp.text();
      if (!raw) return null;
      let payload = raw;
      if (/json|javascript/i.test(resp.headers.get('content-type') || '') || /^\s*[{[]/.test(raw)) {
        try { payload = JSON.parse(raw); } catch (e) { payload = raw; }
      }
      const parsed = parseApiPayload(payload);
      captureNetwork(LAYER_API + code, raw);
      if (!apiSample || (!apiSampleOk && parsed)) {
        apiSample = `code=${code} status=${resp.status} -> ` + raw.slice(0, 1200);
        apiSampleOk = !!parsed;
      }
      return parsed;
    } catch (e) {
      return null;
    }
  }

  // 把解析结果并入「房源数据库」（同一房源多次采集只更新，不串位）
  function mergeDetail(code, parsed, rawText) {
    if (!code || !parsed) return;
    let rec = houseDB.get(code);
    if (!rec) {
      rec = { code, maintainScore: null, unfinished: null, tasks: [], text: '', rawTip: '', rawResponse: '' };
      houseDB.set(code, rec);
    }
    if (parsed.maintainScore !== null && parsed.maintainScore !== undefined) rec.maintainScore = parsed.maintainScore;
    if (parsed.unfinished !== null && parsed.unfinished !== undefined) rec.unfinished = parsed.unfinished;
    if (parsed.tasks && parsed.tasks.length) rec.tasks = parsed.tasks;
    if (parsed.text) { rec.text = parsed.text; rec.rawTip = parsed.text; }
    if (rawText) rec.rawResponse = rawText.slice(0, 4000);
    else if (rawCache.has(code)) rec.rawResponse = rawCache.get(code);
    rec.updatedAt = Date.now();
  }

  // 接住页面自身发出的网络响应（fetch / XHR），按 housedelCode 存入房源数据库
  function captureNetwork(url, text) {
    if (!text || typeof text !== 'string' || text.length < 4) return;
    const isScoreUrl = /layer|score|maintain|tooltip|task/i.test(String(url || ''));
    if (!isScoreUrl && !/维护分|维护任务/.test(text)) return;
    const m = String(url || '').match(/housedelCode[=:]\s*["']?(\d{8,16})/i);
    const code = m ? m[1] : '';
    if (code) rawCache.set(code, text.slice(0, 4000));
    if (!firstRawSample || (!/维护分|维护任务/.test(firstRawSample) && /维护分|维护任务/.test(text))) {
      firstRawSample = (code ? `[${code}] ` : '') + text.slice(0, 1500);
    }
    let payload = text;
    if (/^\s*[{[]/.test(text)) { try { payload = JSON.parse(text); } catch (e) {} }
    const parsed = parseApiPayload(payload);
    if (parsed && code) mergeDetail(code, parsed, text);
    return parsed;
  }

  // 在页面加载时就装上网络钩子，页面发请求生成黑底悬浮框时直接把响应接住
  function installNetworkHook() {
    if (window.__hzLayerHook) return;
    window.__hzLayerHook = true;
    const origFetch = window.fetch;
    if (typeof origFetch === 'function') {
      window.fetch = function (input) {
        const url = typeof input === 'string' ? input : (input && input.url) || '';
        return origFetch.apply(this, arguments).then((resp) => {
          if (/layer|score|maintain|tooltip|task/i.test(url)) {
            try { resp.clone().text().then((t) => captureNetwork(url, t)).catch(() => {}); } catch (e) {}
          }
          return resp;
        });
      };
    }
    const origOpen = XMLHttpRequest.prototype.open;
    const origSend = XMLHttpRequest.prototype.send;
    XMLHttpRequest.prototype.open = function (method, url) {
      this.__hzUrl = String(url || '');
      return origOpen.apply(this, arguments);
    };
    XMLHttpRequest.prototype.send = function () {
      this.addEventListener('load', () => {
        try { captureNetwork(this.__hzUrl, this.responseText || ''); } catch (e) {}
      });
      return origSend.apply(this, arguments);
    };
  }

  function fireBadgeHover(badge, leave) {
    if (!badge) return;
    const r = badge.getBoundingClientRect();
    const opts = { bubbles: true, cancelable: true, view: window,
      clientX: r.left + r.width / 2, clientY: r.top + r.height / 2 };
    const names = leave ? ['mouseleave', 'mouseout'] : ['mouseenter', 'mouseover'];
    names.forEach((n) => { try { badge.dispatchEvent(new MouseEvent(n, opts)); } catch (e) {} });
    try {
      badge.dispatchEvent(new PointerEvent(leave ? 'pointerleave' : 'pointerenter',
        Object.assign({}, opts, { pointerType: 'mouse' })));
    } catch (e) {}
  }

  // 按批次触发页面原本的悬浮请求，由网络钩子 + DOM 黑底框双路接住任务明细
  async function triggerPageHover(entries, codes) {
    const need = [];
    entries.forEach((e, i) => {
      const rec = houseDB.get(codes[i]);
      // 已拿到并解析 scoreDetailList（含「全部任务已完成」）的房源无需再悬浮
      if (!rec || !rec.rawResponse || (!rec.tasks.length && !/scoreDetailList/.test(rec.rawResponse))) need.push(i);
    });
    for (let k = 0; k < need.length; k += 6) {
      const slice = need.slice(k, k + 6);
      slice.forEach((i) => fireBadgeHover(entries[i].badge, false));
      await sleep(260);
      // 同时把页面上生成的黑底悬浮框按坐标抓下来，归入对应房源编号
      const pairs = matchTipsToEntries(slice.map((i) => entries[i]), findPortalTips(), new Set());
      pairs.forEach((t, j) => {
        const code = codes[slice[j]];
        const txt = clean(t.box.innerText || t.box.textContent);
        const parsed = parseTipText(txt, t.box);
        if (parsed.maintainScore !== null || parsed.tasks.length || /维护分/.test(txt)) {
          mergeDetail(code, parsed, txt);
        }
      });
      slice.forEach((i) => fireBadgeHover(entries[i].badge, true));
    }
  }

  // 限流并发拉取，避免一次发几十个请求被限流，同时比逐行悬浮快得多
  async function fetchLayerBatch(codes, limit) {
    const n = limit || 6;
    const results = new Map();
    let cursor = 0;
    const worker = async () => {
      while (cursor < codes.length) {
        const i = cursor++;
        const detail = await fetchLayerInfo(codes[i]);
        if (detail) results.set(codes[i], detail);
      }
    };
    await Promise.all(Array.from({ length: Math.min(n, codes.length) }, worker));
    return results;
  }

  /* ================= 5. 解析房源列表行字段 ================= */
  function fieldFromName(name) {
    if (/楼盘|小区|房源名|标题|房源信息/.test(name)) return 'title';
    if (/编号|房源号|house.?id/i.test(name)) return 'id';
    if (/户型|室厅|格局/.test(name)) return 'layout';
    if (/面积|建筑面积|㎡|平方/.test(name)) return 'area';
    if (/单价/.test(name)) return 'unitPrice';
    if (/总价|售价|报价/.test(name)) return 'price';
    if (/楼层/.test(name)) return 'floor';
    if (/朝向/.test(name)) return 'orientation';
    if (/带看/.test(name)) return 'visits';
    if (/房源分|质量分|评分|得分/.test(name)) return 'houseScore';
    if (/挂牌|发布时间|录入时间/.test(name)) return 'listTime';
    if (/维护人|经纪人/.test(name)) return 'maintainer';
    return '';
  }

  function shortCells(row) {
    const out = [];
    const walk = (el) => {
      for (const c of el.children) {
        const t = clean(c.textContent);
        const leaf = c.children.length === 0;
        if (t && (leaf || t.length <= 24)) out.push({ el: c, text: t, leaf, rect: c.getBoundingClientRect() });
        if (!leaf) walk(c);
      }
    };
    walk(row);
    return out;
  }

  function findHeaderMap(row) {
    const table = row.closest('table');
    if (table) {
      const ths = [...table.querySelectorAll('tr th')];
      if (ths.length >= 3) return ths.map((th, i) => ({ name: clean(th.textContent), idx: i }));
    }
    let cont = row.parentElement;
    for (let depth = 0; depth < 5 && cont; depth++, cont = cont.parentElement) {
      const kids = [...cont.children].filter((c) => c !== row);
      const hit = (arr) => arr.filter((c) => clean(c.textContent).length <= 12 && fieldFromName(clean(c.textContent))).length;
      if (hit(kids) >= 2) return kids.map((c) => ({ name: clean(c.textContent), rect: c.getBoundingClientRect() }))
        .filter((h) => h.name.length <= 12);
      for (const k of kids) {
        if (k.contains(row)) continue;
        const ks = [...k.children];
        if (hit(ks) >= 2) return ks.map((c) => ({ name: clean(c.textContent), rect: c.getBoundingClientRect() }))
          .filter((h) => h.name.length <= 12);
      }
    }
    return [];
  }

  function cellAtX(cells, hRect) {
    const cands = cells.filter((c) => c.rect.width > 0 &&
      c.rect.left >= hRect.left - 40 && c.rect.left < hRect.right + 40);
    cands.sort((a, b) => Math.abs(a.rect.left - hRect.left) - Math.abs(b.rect.left - hRect.left));
    return cands.find((c) => c.text.length <= 24) || cands[0] || null;
  }

  function parseRowFields(row, rowText) {
    const rec = {
      title: '', id: '', layout: '', area: '', price: '', unitPrice: '', floor: '',
      orientation: '', visits: '', houseScore: '', listTime: '', maintainer: '',
      maintainerLevel: '', inferred: false, url: ''
    };
    const cells = shortCells(row);
    const q = (sel) => { const e = row.querySelector(sel); return e ? clean(e.textContent) : ''; };

    // ⓪ 本页面的准确列结构：与网页表头逐列对应
    if (/ked-table-row/.test(typeof row.className === 'string' ? row.className : '')) {
      rec.title = q('a.community-name');
      rec.id = q('.house-code') || row.getAttribute('data-row-key') || q('input[data-house-code]');
      rec.layout = q('.unit-type');
      rec.area = q('.area-size');
      rec.price = q('.total-price');
      rec.unitPrice = q('.unit-price');
      rec.floor = q('.floor');
      rec.orientation = q('.orientation');
      rec.visits = q('.visit-count');
      rec.houseScore = q('.sys-score');
      rec.listTime = q('.create-time');
      const mBox = row.querySelector('.reconfig-maintainer .maintainer') || row.querySelector('.reconfig-maintainer');
      if (mBox) {
        const lv = mBox.querySelector('.re-margin');
        rec.maintainerLevel = lv ? clean(lv.textContent) : '';
        rec.maintainer = clean(mBox.textContent.replace(lv ? lv.textContent : '', ''));
      }
      const a = row.querySelector('a.community-name[href]');
      if (a) rec.url = new URL(a.getAttribute('href'), location.href).href;
      return rec;
    }

    const header = findHeaderMap(row);

    // ① 表头映射（最可靠）
    header.forEach((h) => {
      const key = fieldFromName(h.name);
      if (!key || rec[key]) return;
      let val = '';
      if (h.idx != null) {
        const tds = row.querySelectorAll('td');
        if (tds[h.idx]) val = clean(tds[h.idx].textContent);
      } else if (h.rect) {
        const cell = cellAtX(cells, h.rect);
        val = cell ? cell.text : '';
      }
      if (val && val.length <= 80) rec[key] = val;
    });

    // ② 先按「独立小格子」解析，避免 4-1-1 与 90.8平 连写时被误并成 190.8平
    const findCell = (pred) => cells.filter((c) => pred(c.text))
      .sort((a, b) => (a.leaf ? 0 : 1) - (b.leaf ? 0 : 1) || a.text.length - b.text.length)[0];
    const fmtLayout = (s) => {
      const m = String(s).replace(/\s+/g, '').match(/^(\d+)-(\d+)-(\d+)$/);
      return m ? `${m[1]}室${m[2]}厅${m[3]}卫` : String(s);
    };
    const idCell = findCell((t) => /^\d{10,14}$/.test(t));
    if (idCell) rec.id = rec.id || idCell.text;
    const layoutCell = findCell((t) => /^\d+\s*室\s*\d+\s*厅\s*\d+\s*卫$|^\d+\s*-\s*\d+\s*-\s*\d+/.test(t));
    if (layoutCell) rec.layout = rec.layout || fmtLayout(layoutCell.text);
    const areaCell = findCell((t) => /^\d+(?:\.\d+)?\s*(?:平|㎡|平方米|m²)$/i.test(t));
    if (areaCell) rec.area = rec.area || areaCell.text.replace(/\s*(?:平|㎡|平方米|m²)$/i, '') + '㎡';
    const priceCell = findCell((t) => /^\d+(?:\.\d+)?\s*万$/.test(t));
    if (priceCell) rec.price = rec.price || priceCell.text;

    // ③ 再按整行文本兜底
    const idM = rowText.match(/(\d{10,14})/);
    if (idM) {
      rec.id = rec.id || idM[1];
      if (!rec.title) rec.title = clean(rowText.slice(0, idM.index));
    }
    if (!rec.title) {
      const link = [...row.querySelectorAll('a[href]')].find((a) => /ershoufang|house\/\d+/i.test(a.href));
      if (link) rec.title = clean(link.textContent).slice(0, 60);
    }
    const layoutM = rowText.match(/(\d+\s*室\s*\d+\s*厅\s*\d+\s*卫|\d+\s*-\s*\d+\s*-\s*\d+)/);
    if (layoutM) rec.layout = rec.layout || fmtLayout(layoutM[1]);
    const areaM = rowText.match(/(?<![\d.\-])(\d+(?:\.\d+)?)\s*(?:平|㎡|平方米|m²)/i);
    if (areaM) rec.area = rec.area || areaM[1] + '㎡';
    const priceM = rowText.match(/(?<![\d.])(\d+(?:\.\d+)?)\s*万/);
    if (priceM) rec.price = rec.price || priceM[1] + '万';

    const visitM = rowText.match(/带看[^\d]{0,8}(\d+(?:\.\d+)?)/) || rowText.match(/(\d+(?:\.\d+)?)\s*次带看/);
    if (visitM) rec.visits = rec.visits || visitM[1];
    const scoreM = rowText.match(/房源分[^\d]{0,6}(\d+(?:\.\d+)?)/) || rowText.match(/质量分[^\d]{0,6}(\d+(?:\.\d+)?)/);
    if (scoreM) rec.houseScore = rec.houseScore || scoreM[1];

    // ③ 按类名/位置补齐「带看量、房源分」（如 990万 后面紧挨的 10 和 90）
    for (const c of cells) {
      const cls = typeof c.el.className === 'string' ? c.el.className : '';
      const v = c.text.replace(/[次分]/g, '').trim();
      if (!/^\d{1,4}(?:\.\d+)?$/.test(v)) continue;
      if (/visit|daikan|look/i.test(cls) && !rec.visits) rec.visits = v;
      if (/score|house.?score|fen/i.test(cls) && !rec.houseScore) rec.houseScore = v;
    }
    if (!rec.visits || !rec.houseScore) {
      const priceAnchor = priceCell || cells.find((c) => /^\d+(?:\.\d+)?万$/.test(c.text));
      const nums = cells
        .filter((c) => /^\d{1,4}(?:\.\d+)?$/.test(c.text) && c.text !== rec.id &&
          !(priceAnchor && c.rect.left < priceAnchor.rect.left) &&
          !/score|visit|daikan|fen/i.test(typeof c.el.className === 'string' ? c.el.className : ''))
        .sort((a, b) => a.rect.left - b.rect.left);
      const uniq = [];
      nums.forEach((n) => {
        if (!uniq.some((u) => u.text === n.text && Math.abs(u.rect.left - n.rect.left) < 12)) uniq.push(n);
      });
      if (uniq.length >= 2) {
        if (!rec.visits) { rec.visits = uniq[0].text; rec.inferred = true; }
        if (!rec.houseScore) { rec.houseScore = uniq[1].text; rec.inferred = true; }
      } else if (uniq.length === 1) {
        const v = uniq[0].text;
        if (!rec.visits && parseFloat(v) <= 300) { rec.visits = v; rec.inferred = true; }
        else if (!rec.houseScore) { rec.houseScore = v; rec.inferred = true; }
      }
    }
    return rec;
  }

  function buildRecord(entry, tip, apiDetail) {
    const { row, badge } = entry;
    const rowText = clean(row.textContent);
    const fields = parseRowFields(row, rowText);
    const mCell = row.querySelector('.reconfig-maintainPercentage');
    const badgeCtx = mCell ? clean(mCell.textContent) : clean(badge.parentElement ? badge.parentElement.textContent : '');
    const gradeM = clean(badge.textContent).match(/[优良中差]/);
    const pctM = badgeCtx.match(/(\d{1,3}(?:\.\d+)?)\s*%/) || rowText.match(/(\d{1,3}(?:\.\d+)?)\s*%/);
    const code = rowHouseCode(row);
    const db = houseDB.get(code) || null;
    const detail = (db && (db.tasks.length || db.maintainScore !== null)) ? db : apiDetail;
    const text = (detail && (detail.text || detail.rawTip)) || tip.text || '';

    let maintainScore = null, unfinished = null, tasks = [];
    // 优先用「房源数据库」里接住的接口/悬浮框数据
    if (detail) {
      maintainScore = detail.maintainScore;
      unfinished = detail.unfinished;
      tasks = detail.tasks || [];
    }
    // 数据库没覆盖到的，用悬浮框内容补齐
    const fallback = !detail || (maintainScore === null && !tasks.length);
    if (fallback) {
      const t = parseTipText(text, tip.node);
      if (maintainScore === null) maintainScore = t.maintainScore;
      if (unfinished === null) unfinished = t.unfinished;
      if (!tasks.length) tasks = t.tasks;
    }
    const link = [...row.querySelectorAll('a[href]')].find((a) => /ershoufang|house\/\d+/i.test(a.href));

    return Object.assign({
      idx: 0,
      url: fields.url || (link ? link.href : ''),
      pct: pctM ? parseFloat(pctM[1]) : null,
      grade: gradeM ? gradeM[0] : '',
      maintainScore,
      unfinished: unfinished === null ? (tasks.length || 0) : unfinished,
      tasks,
      rawTip: text
    }, fields);
  }

  function dedupe(list) {
    const seen = new Set();
    return list.filter((r) => {
      const key = r.id || (r.title + '|' + r.pct + '|' + r.maintainScore);
      if (seen.has(key)) return false;
      seen.add(key);
      return true;
    });
  }

  /* ================= 6. 翻页与采集 ================= */
  function findNextPage() {
    const sels = [
      '.ked-pagination .next:not(.disabled)', '.ked-pagination-next:not(.disabled)',
      '.pagination .next:not(.disabled)', 'a.next:not(.disabled)',
      '[title="下一页"]', 'a[aria-label="下一页"]', 'button[aria-label="下一页"]'
    ];
    for (const s of sels) {
      const el = document.querySelector(s);
      if (el && !/disabled|不可用/.test((el.className || '') + ' ' + (el.getAttribute('aria-disabled') || ''))) return el;
    }
    return [...document.querySelectorAll('a,button,span,div')].find((e) =>
      clean(e.textContent) === '下一页' && e.children.length === 0 && !/disabled/.test(e.className || '')) || null;
  }

  function formatCollectedAt() {
    const d = new Date();
    const p = (n) => String(n).padStart(2, '0');
    return `${d.getFullYear()}年${p(d.getMonth() + 1)}月${p(d.getDate())}日 ${p(d.getHours())}:${p(d.getMinutes())}`;
  }

  function rowHouseCode(row) {
    const k = row.getAttribute('data-row-key');
    if (k && /^\d+$/.test(k)) return k;
    const s = row.querySelector('.house-code');
    if (s && /^\d+$/.test(clean(s.textContent))) return clean(s.textContent);
    const inp = row.querySelector('input[data-house-code]');
    return inp ? inp.getAttribute('data-house-code') : '';
  }

  // 清空当前看板数据与缓存，准备按网页当前显示的房源重新采集
  function clearBoardData() {
    rowsData = [];
    houseDB.clear();
    rawCache.clear();
    firstRawSample = '';
    apiSample = '';
    apiSampleOk = false;
    apiOkTotal = 0;
    inferredCount = 0;
    collectedAt = '';
    selectedIdx = null;
    if (panel) {
      ['#hz-filter-grade', '#hz-filter-maintainer', '#hz-filter-near', '#hz-filter-kw'].forEach((sel) => {
        const el = panel.querySelector(sel);
        if (el) el.value = '';
      });
      const u = panel.querySelector('#hz-only-undone');
      if (u) { u.checked = false; onlyUndone = false; }
      const clock = panel.querySelector('#hz-clock');
      if (clock) clock.textContent = '采集于 --';
    }
    render();
  }

  // 已有数据时先询问是否保存，避免切换房源列表后误覆盖上一版结果
  function askBeforeCollect() {
    if (collecting || switching) return;
    if (!rowsData.length || !saveAsk) { collect(); return; }
    const numEl = saveAsk.querySelector('#hz-ask-count');
    if (numEl) numEl.textContent = String(rowsData.length);
    saveAsk.style.display = 'flex';
    const close = () => { saveAsk.style.display = 'none'; };
    const onKey = (e) => {
      if (e.key === 'Escape') { document.removeEventListener('keydown', onKey); close(); }
    };
    document.addEventListener('keydown', onKey);
    saveAsk.onclick = (e) => {
      if (e.target === saveAsk) { document.removeEventListener('keydown', onKey); close(); return; }
      const btn = e.target.closest('[data-ask]');
      if (!btn) return;
      const act = btn.getAttribute('data-ask');
      document.removeEventListener('keydown', onKey);
      close();
      if (act === 'save') {
        switching = true;
        exportHTML();
        setTimeout(() => { switching = false; clearBoardData(); collect(); }, 400);
      } else if (act === 'discard') {
        clearBoardData();
        collect();
      }
    };
  }

  async function collect() {
    if (collecting) return;
    collecting = true;
    apiSample = '';
    apiSampleOk = false;
    apiOkTotal = 0;
    collectedAt = formatCollectedAt();
    showBusy();
    updateBusyHead(1, 0);
    setStatus('正在采集，请稍候...');
    try {
      const all = [];
      let page = 1, directTotal = 0, hoverTotal = 0;
      let lastPageFp = '', stuckPages = 0;
      while (true) {
        await sleep(80);
        let entries = findBadgeEntries();
        if (!entries.length && page === 1) {
          for (let w = 0; w < 16 && !entries.length; w++) {
            await sleep(500);
            entries = findBadgeEntries();
          }
        }
        if (!entries.length) { setStatus('没有找到等级标记，请点「检查页面」把结果发给我'); break; }
        const fp = entries.map((e) => rowHouseCode(e.row)).join(',');
        stuckPages = fp === lastPageFp ? stuckPages + 1 : 0;
        lastPageFp = fp;
        if (stuckPages >= 3) {
          setStatus(`连续 3 次翻页内容未变化，已自动停止（第 ${page} 页，累计 ${all.length} 套）`);
          break;
        }
        updateBusyHead(page, all.length);
        setStatus(`第 ${page} 页：直连接口读取 ${entries.length} 套维护明细...`);

        // 主路径：按房源编号并发直连 queryLayerScoreInfo 接口，新页面无需鼠标悬浮即可拿到维护分和未完成任务
        const codes = entries.map((e) => rowHouseCode(e.row));
        const apiMap = await fetchLayerBatch(codes, 6);
        apiOkTotal += apiMap.size;
        // 把接口响应按房源编号写入房源数据库
        apiMap.forEach((detail, code) => mergeDetail(code, detail));

        // 触发页面原本的悬浮请求，由网络钩子接住黑底框对应的任务明细
        await triggerPageHover(entries, codes);

        // 兜底路径：页面已渲染的黑底悬浮框按坐标一对一归入房源数据库
        const matched = new Map();
        const usedBoxes = new Set();
        if (apiMap.size < entries.length) {
          const missingIdx = [];
          entries.forEach((e, i) => { if (!apiMap.has(codes[i])) missingIdx.push(i); });
          const subEntries = missingIdx.map((i) => entries[i]);
          const pairs = matchTipsToEntries(subEntries, findPortalTips(), usedBoxes);
          pairs.forEach((t, k) => {
            matched.set(missingIdx[k], t);
            const code = codes[missingIdx[k]];
            const parsed = parseTipText(clean(t.box.innerText || t.box.textContent), t.box);
            if (parsed.maintainScore !== null || parsed.tasks.length) mergeDetail(code, parsed);
          });
          matched.forEach((t) => usedBoxes.add(t.box));
          directTotal += matched.size;
        }

        for (let i = 0; i < entries.length; i++) {
          const apiDetail = apiMap.get(codes[i]) || null;
          let tip = matched.get(i) || null;
          if (!apiDetail && !tip) {
            tip = await readTooltip(entries[i].badge, usedBoxes);
            if (tip.node) usedBoxes.add(tip.node);
            hoverTotal++;
          }
          all.push(buildRecord(entries[i], tip ? tipToResult(tip) : { text: '', node: null }, apiDetail));
          if (i % 20 === 0) setStatus(`第 ${page} 页：${i + 1} / ${entries.length}`);
          if (i % 10 === 0) updateBusyHead(page, all.length);
        }
        const hovered = entries.length - apiMap.size - matched.size;
        setStatus(`第 ${page} 页完成（接口直取 ${apiMap.size} 套，悬浮框 ${matched.size} 套，补悬浮 ${Math.max(0, hovered)} 套），累计 ${all.length} 套`);
        if (!autoPageOn) break;
        const next = findNextPage();
        if (!next) { setStatus(`已到最后一页，共 ${page} 页`); break; }
        const firstRow = document.querySelector('tr[data-row-key]');
        const keyBefore = firstRow ? firstRow.getAttribute('data-row-key') : '';
        next.click();
        // 等首行房源编号变化即翻页完成，比固定等待更快也更稳
        for (let w = 0; w < 40; w++) {
          await sleep(100);
          const now = document.querySelector('tr[data-row-key]');
          if (now && now.getAttribute('data-row-key') !== keyBefore) break;
        }
        updateBusyHead(page, all.length);
        page++;
      }
      collectedAt = formatCollectedAt();
      rowsData = dedupe(all).map((r, i) => Object.assign(r, { idx: i + 1 }));
      inferredCount = rowsData.filter((r) => r.inferred).length;
      selectedIdx = (rowsData.find((r) => r.unfinished > 0) || rowsData[0] || {}).idx || null;
      const clockEl = panel.querySelector('#hz-clock');
      if (clockEl) clockEl.textContent = `采集于 ${collectedAt}`;
      render();
      const withTasks = rowsData.filter((r) => r.tasks.length > 0).length;
      setStatus(`采集完成（${collectedAt}）：${rowsData.length} 套，${withTasks} 套读到未完成任务明细（接口直取 ${apiOkTotal}，悬浮框直读 ${directTotal}，悬浮补采 ${hoverTotal}；房源库 ${houseDB.size} 套）` +
        (inferredCount ? `；${inferredCount} 套的带看量/房源分按位置推断，可点「检查页面」核对` : ''));
    } catch (err) {
      setStatus('采集出错：' + (err && err.message ? err.message : String(err)));
    } finally {
      collecting = false;
      hideBusy();
    }
  }

  /* ================= 7. 美化面板 ================= */
  function ensurePanel() {
    if (panel) return panel;
    panel = document.createElement('div');
    panel.id = 'hz-maintain-panel';
    panel.innerHTML = `
      <style>
        #hz-maintain-panel{position:fixed;right:24px;top:24px;width:min(1520px,calc(100vw - 48px));height:min(860px,calc(100vh - 48px));
          background:#fff;color:#1e293b;z-index:2147483000;border-radius:14px;
          box-shadow:0 24px 64px rgba(15,23,42,.20),0 2px 8px rgba(15,23,42,.06);
          display:none;flex-direction:column;overflow:hidden;font:13px/1.55 -apple-system,BlinkMacSystemFont,"Microsoft YaHei","PingFang SC",sans-serif;}
        #hz-maintain-panel *{box-sizing:border-box;}
        #hz-maintain-panel .hz-hd{background:linear-gradient(115deg,#17345c 0%,#1e4d8f 55%,#2563eb 100%);
          color:#fff;padding:14px 20px;display:flex;align-items:center;gap:12px;flex:none;
          cursor:move;user-select:none;-webkit-user-select:none;}
        #hz-maintain-panel .hz-logo{width:34px;height:34px;border-radius:9px;background:#2f6fed;color:#fff;
          display:flex;align-items:center;justify-content:center;font-size:16px;font-weight:700;letter-spacing:1px;
          border:1px solid rgba(255,255,255,.35);box-shadow:0 2px 8px rgba(0,0,0,.18);}
        #hz-maintain-panel .hz-hd h2{margin:0;font-size:17px;font-weight:700;color:#fff;letter-spacing:.4px;
          text-shadow:0 1px 2px rgba(0,0,0,.18);}
        #hz-maintain-panel .hz-hd .hz-meta{display:inline-block;margin-left:10px;font-size:11.5px;font-weight:500;
          letter-spacing:0;color:rgba(255,255,255,.88);background:rgba(255,255,255,.14);
          padding:2px 9px;border-radius:12px;border:1px solid rgba(255,255,255,.2);vertical-align:middle;}
        #hz-maintain-panel .hz-hd .hz-sub{font-size:11px;color:#dbeafe;margin-top:2px;}
        #hz-maintain-panel .hz-clock{margin-left:12px;font-size:12px;color:#fff;background:rgba(255,255,255,.16);
          border:1px solid rgba(255,255,255,.28);padding:5px 10px;border-radius:7px;
          font-variant-numeric:tabular-nums;white-space:nowrap;}
        #hz-maintain-panel .hz-btns{margin-left:auto;display:flex;gap:7px;flex-wrap:wrap;}
        #hz-maintain-panel button{font:inherit;font-size:12px;padding:6px 12px;border-radius:7px;cursor:pointer;
          border:1px solid #dbe3ec;background:#fff;color:#334155;transition:.15s;}
        #hz-maintain-panel button:hover{background:#f1f5f9;border-color:#c7d4e2;}
        #hz-maintain-panel .hz-hd button{background:rgba(255,255,255,.15);border-color:rgba(255,255,255,.35);
          color:#fff;font-weight:600;}
        #hz-maintain-panel .hz-hd button:hover{background:rgba(255,255,255,.28);border-color:rgba(255,255,255,.55);}
        #hz-maintain-panel .hz-hd #hz-usage-btn{box-sizing:border-box;display:inline-flex;align-items:center;justify-content:center;
          width:22px!important;height:22px!important;min-width:22px!important;max-width:22px!important;min-height:22px!important;max-height:22px!important;
          padding:0;border:0;border-radius:50%;background:transparent;background-size:20px 20px;background-repeat:no-repeat;background-position:center;
          font-size:0!important;line-height:0;color:transparent;flex:none;transition:opacity .15s;}
        #hz-maintain-panel .hz-hd #hz-usage-btn:hover,#hz-maintain-panel .hz-hd #hz-usage-btn:focus-visible{background:transparent;opacity:.82;outline:none;}
        .hz-stats{display:grid;grid-template-columns:repeat(5,1fr);gap:10px;padding:12px 20px;background:#f6f8fb;
          border-bottom:1px solid #e8eef5;flex:none;}
        .hz-stat{background:#fff;border:1px solid #e7edf5;border-radius:9px;padding:8px 12px;}
        .hz-stat .k{font-size:11px;color:#8191a5;}
        .hz-stat .v{font-size:18px;font-weight:650;color:#162c47;font-variant-numeric:tabular-nums;line-height:1.35;}
        .hz-stat .v small{font-size:11px;font-weight:400;color:#8191a5;margin-left:2px;}
        .hz-bar{padding:10px 20px;display:flex;gap:10px;align-items:center;border-bottom:1px solid #edf1f6;flex:none;flex-wrap:wrap;background:#fff;}
        #hz-maintain-panel select,#hz-maintain-panel input[type=text]{padding:6px 10px;border:1px solid #dbe3ec;border-radius:7px;
          font:inherit;font-size:12px;color:#1e293b;background:#fff;outline:none;}
        #hz-maintain-panel select:focus,#hz-maintain-panel input[type=text]:focus{border-color:#3b82f6;box-shadow:0 0 0 3px rgba(59,130,246,.12);}
        .hz-bar label{display:flex;align-items:center;gap:5px;font-size:12px;color:#475569;cursor:pointer;user-select:none;}
        .hz-tip{margin-left:auto;color:#94a3b8;font-size:11px;}
        .hz-split{flex:1;display:flex;flex-direction:column;min-height:0;}
        .hz-table-wrap{flex:1 1 55%;overflow:auto;min-height:140px;background:#fff;}
        #hz-maintain-panel table{width:100%;min-width:1320px;border-collapse:collapse;font-size:12.5px;}
        #hz-maintain-panel tbody tr[data-idx] > td:has(input[type=checkbox]){display:none !important;}
        #hz-maintain-panel th{position:sticky;top:0;background:#f8fafc;color:#64748b;font-weight:600;font-size:11.5px;
          text-align:left;padding:10px 14px;border-bottom:1px solid #e5ebf2;white-space:nowrap;cursor:pointer;z-index:1;}
        #hz-maintain-panel th:hover{color:#1e3a5f;background:#f1f5f9;}
        #hz-maintain-panel td{padding:9px 14px;border-bottom:1px solid #f1f5f9;vertical-align:middle;}
        #hz-maintain-panel tbody tr{cursor:pointer;transition:background .12s;}
        #hz-maintain-panel tbody tr:hover td{background:#f6faff;}
        #hz-maintain-panel tbody tr.hz-sel td{background:#eaf2ff;}
        #hz-maintain-panel tbody tr.hz-sel td:first-child{box-shadow:inset 3px 0 0 #2f6fed;}
        #hz-maintain-panel tbody tr.hz-near-a td{background:#e9f8f0;}
        #hz-maintain-panel tbody tr.hz-near-a td:first-child{box-shadow:inset 3px 0 0 #34d399;}
        #hz-maintain-panel tbody tr.hz-near-b td{background:#fff8e6;}
        #hz-maintain-panel tbody tr.hz-near-b td:first-child{box-shadow:inset 3px 0 0 #fbbf24;}
        .hz-near-tag{display:inline-flex;align-items:center;height:18px;padding:0 6px;border-radius:4px;
          font-size:10px;font-weight:650;margin-left:6px;vertical-align:middle;white-space:nowrap;}
        .hz-near-a .hz-near-tag{background:#d1fae5;color:#047857;}
        .hz-near-b .hz-near-tag{background:#fef3c7;color:#b45309;}
        .hz-fstats{margin-left:12px;font-size:12px;color:#475569;white-space:nowrap;
          background:#f6f9fd;border:1px solid #e3ebf5;border-radius:7px;padding:5px 11px;}
        .hz-fstats b{color:#162c47;font-weight:650;}
        .hz-fstats .hz-t-you{color:#0e8a4b;font-weight:650;}
        .hz-fstats .hz-t-liang{color:#c2740a;font-weight:650;}
        .hz-title{font-weight:600;color:#162c47;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;max-width:280px;}
        .hz-id{color:#94a3b8;font-size:11px;font-variant-numeric:tabular-nums;margin-top:1px;}
        .hz-id a,.hz-who a{color:#2f6fed;text-decoration:none;font-variant-numeric:tabular-nums;}
        .hz-id a:hover,.hz-who a:hover{text-decoration:underline;}
        .hz-num{font-variant-numeric:tabular-nums;white-space:nowrap;color:#334155;}
        .hz-price{font-weight:650;color:#c2410c;font-variant-numeric:tabular-nums;white-space:nowrap;}
        .hz-ctr{text-align:center;}
        .hz-grade{display:inline-flex;align-items:center;justify-content:center;min-width:22px;height:20px;padding:0 6px;
          border-radius:5px;font-size:11px;font-weight:650;margin-left:6px;}
        .g-优{background:#e6f7ee;color:#0e8a4b}.g-良{background:#e8f1ff;color:#2563eb}
        .g-中{background:#fff3e0;color:#c2740a}.g-差{background:#fdeaea;color:#d13b3b}
        .hz-mcell{min-width:130px;}
        .hz-barline{height:4px;border-radius:3px;background:#e9eef5;margin-top:5px;overflow:hidden;}
        .hz-barline i{display:block;height:100%;border-radius:3px;background:#3b82f6;}
        .hz-detail{flex:0 0 auto;height:270px;border-top:8px solid #f1f5f9;background:#fbfcfe;display:flex;flex-direction:column;}
        .hz-dh{padding:11px 20px 9px;border-bottom:1px solid #e9eef5;display:flex;align-items:center;gap:10px;flex-wrap:wrap;background:#fff;}
        .hz-dh h3{margin:0;font-size:13.5px;font-weight:650;color:#162c47;}
        .hz-dh .hz-who{color:#475569;font-size:12px;}
        .hz-pill{display:inline-flex;align-items:center;padding:2px 9px;border-radius:20px;font-size:11px;font-weight:600;}
        .hz-pill-red{background:#fdeaea;color:#c93636}
        .hz-pill-green{background:#e6f7ee;color:#0e8a4b}
        .hz-pill-blue{background:#e8f1ff;color:#2563eb}
        .hz-dh select{margin-left:auto;max-width:300px;}
        .hz-tasks{padding:14px 20px;overflow:auto;display:grid;grid-template-columns:repeat(auto-fill,minmax(250px,1fr));gap:11px;align-content:start;}
        .hz-task{background:#fff;border:1px solid #e7edf5;border-radius:10px;padding:11px 13px;box-shadow:0 1px 3px rgba(15,23,42,.03);}
        .hz-task .t1{display:flex;align-items:center;justify-content:space-between;gap:8px;}
        .hz-task .tn{font-weight:600;color:#1e293b;}
        .hz-task .ts{font-size:12px;color:#c93636;font-weight:650;font-variant-numeric:tabular-nums;}
        .hz-task .tp{height:6px;border-radius:4px;background:#f1f5f9;margin-top:9px;overflow:hidden;}
        .hz-task .tp i{display:block;height:100%;background:linear-gradient(90deg,#f87171,#ef4444);border-radius:4px;}
        .hz-task .td{font-size:11px;color:#94a3b8;margin-top:5px;}
        .hz-subs{margin-top:8px;border-top:1px dashed #e2e8f0;padding-top:6px;display:grid;gap:4px;}
        .hz-sub{display:flex;justify-content:space-between;gap:8px;font-size:11px;color:#64748b;}
        .hz-sub span:last-child{color:#c93636;font-weight:600;font-variant-numeric:tabular-nums;white-space:nowrap;}
        .hz-done{padding:26px;text-align:center;color:#0e8a4b;font-size:13px;}
        .hz-done b{display:block;font-size:15px;margin-bottom:4px;}
        .hz-foot{padding:7px 20px;border-top:1px solid #e8eef5;background:#f6f8fb;font-size:11.5px;color:#7c8ca0;
          display:flex;gap:14px;flex:none;}
        #hz-fab{position:fixed;right:24px;bottom:24px;z-index:2147482999;background:linear-gradient(120deg,#1e3a5f,#2f6fed);
          color:#fff;border:1px solid rgba(255,255,255,.24);padding:11px 18px;border-radius:24px;
          cursor:grab;touch-action:none;user-select:none;-webkit-user-select:none;
          font:600 13px/1 -apple-system,"Microsoft YaHei",sans-serif;box-shadow:0 8px 24px rgba(47,111,237,.35);}
        #hz-fab:hover{filter:brightness(1.08);}
        #hz-fab.hz-dragging{cursor:grabbing;}
        .hz-empty{padding:40px;text-align:center;color:#94a3b8;}
        #hz-busy-mask{position:fixed;left:50%;top:64px;transform:translateX(-50%);z-index:2147483600;
          display:none;flex-direction:column;align-items:center;gap:8px;width:min(560px,calc(100vw - 32px));
          padding:20px 26px;border-radius:16px;pointer-events:none;
          background:linear-gradient(135deg,#0f294a 0%,#1e4d8c 55%,#2563eb 100%);color:#fff;
          box-shadow:0 20px 60px rgba(15,23,42,.38),0 0 0 4px rgba(255,255,255,.18);
          font:13px/1.5 -apple-system,BlinkMacSystemFont,"Microsoft YaHei",sans-serif;
          animation:hzBusyPulse 1.6s ease-in-out infinite;}
        @keyframes hzBusyPulse{0%,100%{box-shadow:0 20px 60px rgba(15,23,42,.38),0 0 0 4px rgba(255,255,255,.18)}
          50%{box-shadow:0 24px 70px rgba(37,99,235,.55),0 0 0 8px rgba(255,255,255,.12)}}
        #hz-busy-mask .hz-b-title{display:flex;align-items:center;gap:12px;font-size:23px;font-weight:800;letter-spacing:1px;}
        #hz-busy-mask .hz-b-spin{width:26px;height:26px;border-radius:50%;border:3px solid rgba(255,255,255,.35);
          border-top-color:#fff;animation:hzBusySpin .8s linear infinite;flex:none;}
        @keyframes hzBusySpin{to{transform:rotate(360deg)}}
        #hz-busy-mask .hz-b-warn{font-size:12.5px;color:#fef08a;font-weight:600;text-align:center;}
        #hz-busy-mask .hz-b-nums{display:flex;gap:20px;font-size:14px;font-weight:650;font-variant-numeric:tabular-nums;flex-wrap:wrap;justify-content:center;}
        #hz-busy-mask .hz-b-nums b{font-size:20px;}
        #hz-busy-mask #hz-busy-line{max-width:100%;font-size:12px;color:rgba(255,255,255,.92);
          background:rgba(0,0,0,.16);padding:4px 10px;border-radius:6px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;}
        #hz-ask-mask{position:fixed;inset:0;z-index:2147483650;background:rgba(15,23,42,.45);
          display:none;align-items:center;justify-content:center;padding:16px;
          font:13px/1.6 -apple-system,BlinkMacSystemFont,"Microsoft YaHei",sans-serif;}
        #hz-ask-mask .hz-ask-card{width:min(500px,100%);background:#fff;border-radius:16px;padding:24px 26px 20px;
          box-shadow:0 24px 70px rgba(15,23,42,.35);color:#1e293b;}
        #hz-ask-mask .hz-ask-t{display:flex;align-items:center;gap:10px;font-size:19px;font-weight:750;color:#14263f;}
        #hz-ask-mask .hz-ask-ico{width:34px;height:34px;border-radius:10px;background:#e8f1ff;color:#2563eb;
          display:flex;align-items:center;justify-content:center;font-size:18px;font-weight:800;flex:none;}
        #hz-ask-mask .hz-ask-desc{margin:12px 0 6px;font-size:13px;color:#475569;}
        #hz-ask-mask .hz-ask-desc b{color:#1d4ed8;}
        #hz-ask-mask .hz-ask-note{font-size:12px;color:#94a3b8;margin-bottom:18px;}
        #hz-ask-mask .hz-ask-btns{display:flex;flex-wrap:wrap;gap:9px;justify-content:flex-end;}
        #hz-ask-mask .hz-ask-btns button{font:inherit;font-size:12.5px;font-weight:600;padding:9px 15px;border-radius:8px;
          cursor:pointer;border:1px solid #dbe3ec;background:#fff;color:#334155;}
        #hz-ask-mask .hz-ask-btns button:hover{background:#f1f5f9;}
        #hz-ask-mask .hz-ask-btns button[data-ask="save"]{background:linear-gradient(120deg,#1e4d8c,#2f6fed);
          border-color:#2f6fed;color:#fff;box-shadow:0 4px 12px rgba(47,111,237,.28);}
        #hz-ask-mask .hz-ask-btns button[data-ask="save"]:hover{filter:brightness(1.07);}
        #hz-usage-box{position:fixed;right:24px;top:80px;z-index:2147483645;display:none;
          width:min(620px,calc(100vw - 48px));max-height:calc(100vh - 130px);overflow:auto;
          background:#fff;color:#1e293b;border:1px solid #dbe3ec;border-radius:14px;
          box-shadow:0 22px 64px rgba(15,23,42,.24),0 2px 8px rgba(15,23,42,.06);
          font:13px/1.7 -apple-system,BlinkMacSystemFont,"Microsoft YaHei",sans-serif;}
        #hz-usage-box .hz-u-hd{position:sticky;top:0;background:linear-gradient(120deg,#14263f,#24537f);color:#fff;
          padding:12px 18px;display:flex;align-items:center;gap:10px;border-radius:14px 14px 0 0;}
        #hz-usage-box .hz-u-hd b{font-size:15px;}
        #hz-usage-box .hz-u-hd .hz-u-meta{font-size:11px;color:rgba(255,255,255,.86);font-weight:400;}
        #hz-usage-box .hz-u-close{margin-left:auto;background:rgba(255,255,255,.16);border:1px solid rgba(255,255,255,.3);
          color:#fff;border-radius:6px;padding:3px 10px;cursor:pointer;font:inherit;font-size:12px;}
        #hz-usage-box .hz-u-close:hover{background:rgba(255,255,255,.28);}
        #hz-usage-box .hz-u-body{padding:14px 20px 20px;}
        #hz-usage-box .hz-u-body h1{font-size:17px;color:#14263f;margin:0 0 4px;}
        #hz-usage-box .hz-u-body h2{font-size:14px;color:#1e4d8c;margin:16px 0 6px;padding-bottom:4px;border-bottom:1px solid #e8eef5;}
        #hz-usage-box .hz-u-body p{margin:5px 0;color:#334155;}
        #hz-usage-box .hz-u-body ul,#hz-usage-box .hz-u-body ol{margin:5px 0;padding-left:22px;color:#334155;}
        #hz-usage-box .hz-u-body li{margin:3px 0;}
        #hz-usage-box .hz-u-body b{color:#14263f;}
        #hz-usage-box .hz-u-body code{background:#f1f5f9;color:#1d4ed8;padding:1px 5px;border-radius:4px;font:12px Consolas,monospace;}
        #hz-usage-box .hz-u-tip{padding:0 20px 14px;font-size:11px;color:#94a3b8;}
      </style>
      <div class="hz-hd" id="hz-drag-hd" title="按住标题栏可拖动面板">
        <div class="hz-logo">维</div>
        <div><h2>房源维护度看板<span class="hz-meta" id="hz-meta">${esc(metaLine())}</span></h2><div class="hz-sub">按当前显示的房源列表采集 · 直连维护分接口 · 拖动标题栏移动面板</div></div>
        <div id="hz-clock" class="hz-clock">采集于 --</div>
        <div class="hz-btns">
          <button data-act="refresh">采集</button>
          <button data-act="html">导出看板(HTML)</button>
          <button data-act="csv">导出 Excel(CSV)</button>
          <button data-act="copy">复制表格</button>
          <button data-act="usage" id="hz-usage-btn" title="使用说明（悬停查看、点击固定）" aria-label="使用说明"></button>
          <button data-act="diag">检查页面</button>
          <button data-act="close">关闭</button>
        </div>
      </div>
      <div class="hz-stats" id="hz-stats"></div>
      <div class="hz-bar">
        <select id="hz-filter-grade"><option value="">全部等级</option><option>优</option><option>良</option><option>中</option><option>差</option></select>
        <select id="hz-filter-maintainer"><option value="">全部维护人</option></select>
        <select id="hz-filter-near">
          <option value="">全部房源</option>
          <option value="冲优">一步到优房（66%-70%）</option>
          <option value="冲良">一步到良房（46%-50%）</option>
          <option value="both">一步到优房 + 一步到良房</option>
        </select>
        <input id="hz-filter-kw" type="text" placeholder="搜索楼盘 / 编号 / 未完成任务" style="width:190px">
        <label><input type="checkbox" id="hz-only-undone"> 只看有未完成任务</label>
        <label><input type="checkbox" id="hz-autopage" checked> 自动翻页采集全部</label>
        <div id="hz-filter-stats" class="hz-fstats">共 0 套 · 优房 0 套 · 良房 0 套</div>
        <span class="hz-tip">优房≥71% · 良房≥51% · 浅绿冲优 · 浅黄冲良 · 点行看未完成任务</span>
      </div>
      <div class="hz-split">
        <div class="hz-table-wrap" id="hz-table-wrap"></div>
        <div class="hz-detail" id="hz-detail"></div>
      </div>
      <div class="hz-foot"><span id="hz-status">准备就绪</span><span id="hz-count" style="margin-left:auto"></span></div>
    `;
    document.body.appendChild(panel);
    statusEl = panel.querySelector('#hz-status');
    panel.style.display = 'none';

    // 采集期间悬浮提示框：醒目但不挡操作，采集结束自动消失
    busyMask = document.createElement('div');
    busyMask.id = 'hz-busy-mask';
    busyMask.innerHTML = `
      <div class="hz-b-title"><span class="hz-b-spin"></span><span>还在拉取数据，请勿动</span></div>
      <div class="hz-b-warn">正在自动翻页读取全部房源与维护任务，请保持页面不动、不要关闭或切换</div>
      <div class="hz-b-nums">
        <span>第 <b id="hz-busy-page">1</b> 页</span>
        <span>已采集 <b id="hz-busy-count">0</b> 套</span>
        <span>已用时 <b id="hz-busy-spent">0 分 00 秒</b></span>
      </div>
      <div id="hz-busy-line">正在采集...</div>`;
    document.body.appendChild(busyMask);

    // 已有数据重新采集前的保存询问框
    saveAsk = document.createElement('div');
    saveAsk.id = 'hz-ask-mask';
    saveAsk.innerHTML = `
      <div class="hz-ask-card">
        <div class="hz-ask-t"><span class="hz-ask-ico">?</span><span>当前看板有数据需要保存么？</span></div>
        <div class="hz-ask-desc">看板中已有 <b id="hz-ask-count">0</b> 套采集结果。切换房源列表后重新采集会清空当前看板，建议先导出离线 HTML 看板留存。</div>
        <div class="hz-ask-note">选择「需要」会先导出 HTML 看板再清空重采；选择「不需要」直接清空重采；点空白处或按 Esc 可取消。</div>
        <div class="hz-ask-btns">
          <button data-ask="cancel">取消</button>
          <button data-ask="discard">不需要，直接清空并重采</button>
          <button data-ask="save">需要，先导出HTML看板</button>
        </div>
      </div>`;
    document.body.appendChild(saveAsk);

    // 内置 Markdown 使用说明浮层：鼠标划过按钮显示，划走自动消失；点击按钮可固定阅读
    usageBox = document.createElement('div');
    usageBox.id = 'hz-usage-box';
    usageBox.innerHTML = `
      <div class="hz-u-hd"><b>使用说明</b><button class="hz-u-close" type="button">关闭</button></div>
      <div class="hz-u-body"></div>
      <div class="hz-u-tip">鼠标移到「使用说明」按钮即显示，移开自动隐藏；点击按钮可固定阅读，再点或按 Esc 关闭</div>`;
    document.body.appendChild(usageBox);

    const usageBtn = panel.querySelector('#hz-usage-btn');
    usageBtn.style.backgroundImage = 'url("' + USAGE_ICON + '")';
    usageBtn.addEventListener('mouseenter', openUsage);
    usageBtn.addEventListener('mouseleave', scheduleCloseUsage);
    usageBtn.addEventListener('click', () => {
      if (usagePinned) closeUsage();
      else { usagePinned = true; openUsage(); }
    });
    usageBox.addEventListener('mouseenter', () => {
      if (usageHideTimer) { clearTimeout(usageHideTimer); usageHideTimer = null; }
    });
    usageBox.addEventListener('mouseleave', scheduleCloseUsage);
    usageBox.querySelector('.hz-u-close').addEventListener('click', closeUsage);
    document.addEventListener('keydown', (e) => { if (e.key === 'Escape') closeUsage(); });

    // 悬浮按钮与面板均可自由拖动（区分拖动与点击，避免拖完误触发开关）
    const makeDraggable = (handle, target, boundsFn, onDrag) => {
      let start = null;
      handle.addEventListener('pointerdown', (e) => {
        if (e.button !== 0) return;
        if (e.target.closest('button,select,input,a')) return;
        const r = target.getBoundingClientRect();
        start = { x: e.clientX, y: e.clientY, left: r.left, top: r.top, moved: false };
        try { handle.setPointerCapture(e.pointerId); } catch (err) {}
      });
      handle.addEventListener('pointermove', (e) => {
        if (!start) return;
        const dx = e.clientX - start.x, dy = e.clientY - start.y;
        if (!start.moved && Math.hypot(dx, dy) < 5) return;
        start.moved = true;
        target.style.right = 'auto'; target.style.bottom = 'auto';
        let left = start.left + dx, top = start.top + dy;
        if (boundsFn) {
          const b = boundsFn(target);
          left = Math.min(Math.max(left, b.minL), b.maxL);
          top = Math.min(Math.max(top, b.minT), b.maxT);
        }
        target.style.left = left + 'px';
        target.style.top = top + 'px';
        if (onDrag) onDrag(target);
      });
      const end = () => { start = null; };
      handle.addEventListener('pointerup', end);
      handle.addEventListener('pointercancel', end);
    };

    makeDraggable(panel.querySelector('#hz-drag-hd'), panel, (el) => ({
      minL: -(el.offsetWidth - 180), maxL: window.innerWidth - 180,
      minT: 0, maxT: window.innerHeight - 60
    }));

    const fab = document.createElement('button');
    fab.id = 'hz-fab';
    fab.textContent = '房源维护度看板';
    document.body.appendChild(fab);
    let fabMoved = false;
    fab.addEventListener('pointerdown', () => { fabMoved = false; });
    makeDraggable(fab, fab, (el) => ({
      minL: 0, maxL: Math.max(0, window.innerWidth - el.offsetWidth),
      minT: 0, maxT: Math.max(0, window.innerHeight - el.offsetHeight)
    }), (el) => {
      fabMoved = true;
      el.classList.add('hz-dragging');
      setTimeout(() => el.classList.remove('hz-dragging'), 400);
    });
    fab.addEventListener('click', () => {
      if (fabMoved) { fabMoved = false; return; }
      panel.style.display = panel.style.display === 'none' ? 'flex' : 'none';
    });

    panel.addEventListener('click', (e) => {
      const btn = e.target.closest('button[data-act]');
      if (btn) {
        const act = btn.getAttribute('data-act');
        if (act === 'close') panel.style.display = 'none';
        if (act === 'refresh') askBeforeCollect();
        if (act === 'html') exportHTML();
        if (act === 'csv') exportCSV();
        if (act === 'copy') copyTSV();
        if (act === 'diag') showDiag();
        return;
      }
      const tr = e.target.closest('tr[data-idx]');
      if (tr) { selectedIdx = Number(tr.getAttribute('data-idx')); render(); }
    });
    autoPageOn = panel.querySelector('#hz-autopage').checked;
    panel.querySelector('#hz-autopage').addEventListener('change', (e) => { autoPageOn = e.target.checked; });
    panel.querySelector('#hz-only-undone').addEventListener('change', (e) => { onlyUndone = e.target.checked; render(); });
    panel.querySelector('#hz-filter-grade').addEventListener('change', render);
    panel.querySelector('#hz-filter-maintainer').addEventListener('change', render);
    panel.querySelector('#hz-filter-near').addEventListener('change', render);
    panel.querySelector('#hz-filter-kw').addEventListener('input', render);
    render();
    setStatus('默认自动翻页采集当前列表全部数据，点右上角「采集」开始');
    return panel;
  }

  function parseListTime(s) {
    const t = clean(s);
    if (!t) return null;
    if (/今天/.test(t)) return 0;
    if (/昨天/.test(t)) return 1;
    const d = t.match(/(\d+)\s*天前/);
    if (d) return parseInt(d[1], 10);
    const m = t.match(/(\d+)\s*个月前/);
    if (m) return parseInt(m[1], 10) * 30;
    const dt = t.match(/(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
    if (dt) return Math.floor((Date.now() - new Date(+dt[1], +dt[2] - 1, +dt[3]).getTime()) / 86400000);
    return null;
  }

  function sortVal(r, key) {
    if (key === 'pct') return r.pct;
    if (key === 'maintainScore') return r.maintainScore;
    if (key === 'unfinished') return r.unfinished;
    if (key === 'listTime') return parseListTime(r.listTime);
    if (['price', 'unitPrice', 'area', 'visits', 'houseScore'].includes(key)) {
      const m = clean(r[key]).match(/\d+(?:\.\d+)?/);
      return m ? parseFloat(m[0]) : null;
    }
    return clean(r[key]);
  }

  function getFiltered() {
    const g = panel.querySelector('#hz-filter-grade').value;
    const m = panel.querySelector('#hz-filter-maintainer').value;
    const nr = panel.querySelector('#hz-filter-near').value;
    const kw = clean(panel.querySelector('#hz-filter-kw').value).toLowerCase();
    const list = rowsData.filter((r) => {
      if (g && r.grade !== g) return false;
      if (m && r.maintainer !== m) return false;
      if (nr === 'both' && !nearTier(r)) return false;
      if ((nr === '冲优' || nr === '冲良') && nearTier(r) !== nr) return false;
      if (onlyUndone && !(r.unfinished > 0)) return false;
      if (!kw) return true;
      const hay = (r.title + ' ' + r.id + ' ' + r.grade + ' ' + r.maintainer + ' ' +
        r.tasks.map((t) => t.text).join(' ') + ' ' + r.rawTip).toLowerCase();
      return hay.includes(kw);
    });
    return list.sort((a, b) => {
      const vx = sortVal(a, sortKey), vy = sortVal(b, sortKey);
      const nx = typeof vx === 'number', ny = typeof vy === 'number';
      let c;
      if (nx && ny) c = vx - vy;
      else if (nx) c = -1;
      else if (ny) c = 1;
      else c = String(vx).localeCompare(String(vy), 'zh-CN');
      return sortDesc ? -c : c;
    });
  }

  function renderDetail(list) {
    const box = panel.querySelector('#hz-detail');
    const sel = list.find((r) => r.idx === selectedIdx) || list[0] || null;
    if (!sel) { box.innerHTML = '<div class="hz-done">点击上方房源行，查看该房源未完成任务</div>'; return; }
    const options = list.map((r) =>
      `<option value="${r.idx}" ${r.idx === sel.idx ? 'selected' : ''}>${esc(r.title || r.id || ('房源' + r.idx))}${r.unfinished > 0 ? '（未完成' + r.unfinished + '项）' : ''}</option>`
    ).join('');
    const pill = sel.unfinished > 0
      ? `<span class="hz-pill hz-pill-red">还有 ${sel.unfinished} 个任务未完成</span>`
      : `<span class="hz-pill hz-pill-green">维护任务已全部完成</span>`;
    const scorePill = sel.maintainScore !== null
      ? `<span class="hz-pill hz-pill-blue">维护分 ${sel.maintainScore}分</span>` : '';

    let content = '';
    const dbRec = sel.id ? houseDB.get(sel.id) : null;
    if (!sel.tasks.length) {
      const raw = dbRec && dbRec.rawResponse;
      content = `<div class="hz-done"><b>${sel.unfinished > 0 ? '未读取到任务明细' : '全部维护任务已完成'}</b>
        ${sel.rawTip ? esc(sel.rawTip.slice(0, 200)) : (sel.unfinished > 0 ? '可点「检查页面」核对接口返回' : '')}</div>` +
        (raw ? `<details style="margin:0 20px 14px;text-align:left;font-size:11px;color:#64748b">
          <summary style="cursor:pointer">查看该房源接口原始返回（便于校准）</summary>
          <pre style="white-space:pre-wrap;word-break:break-all;background:#f1f5f9;padding:10px;border-radius:8px;max-height:180px;overflow:auto">${esc(raw)}</pre>
        </details>` : '');
    } else {
      content = `<div class="hz-tasks">` + sel.tasks.map((t) => {
        const pct = (t.got !== null && t.max) ? Math.min(100, Math.round(t.got / t.max * 100)) : 0;
        const done = t.got !== null && t.max !== null && t.got >= t.max;
        const subsHtml = (t.subs && t.subs.length)
          ? `<div class="hz-subs">${t.subs.map((s) =>
              `<div class="hz-sub"><span>${esc(s.name)}</span><span>${s.got}分/${s.max}分</span></div>`).join('')}</div>`
          : '';
        return `<div class="hz-task">
          <div class="t1"><span class="tn">${esc(t.name)}</span>
            <span class="ts" style="${done ? 'color:#0e8a4b' : ''}">${t.got !== null ? t.got + '分 / ' + t.max + '分' : esc(t.text)}</span></div>
          <div class="tp"><i style="width:${done ? 100 : Math.max(3, pct)}%;${done ? 'background:#22c55e' : ''}"></i></div>
          <div class="td">${done ? '已完成' : '待完成 · 还差 ' + (t.max !== null && t.got !== null ? (t.max - t.got) + ' 分' : '待核实')}</div>
          ${subsHtml}
        </div>`;
      }).join('') + `</div>`;
    }
    box.innerHTML = `<div class="hz-dh">
        <h3>未完成任务明细</h3>
        <span class="hz-who">${esc(sel.title || sel.id || '房源')}${sel.id ? ' · <a href="' + esc(houseUrl(sel.id)) + '" target="_blank" rel="noopener" title="打开房源详情">' + esc(sel.id) + '</a>' : ''}</span>
        ${scorePill}${pill}
        <select id="hz-sel-house" title="切换房源">${options}</select>
      </div>${content}`;
    box.querySelector('#hz-sel-house').addEventListener('change', (e) => {
      selectedIdx = Number(e.target.value);
      render();
    });
  }

  // 自定义目标分档：>70%（71%起）为优房，>50%（51%起）为良房
  function tierOf(r) {
    const p = r.pct;
    if (p === null || p === undefined || isNaN(p)) return '未知';
    if (p >= 71) return '优房';
    if (p >= 51) return '良房';
    return '待提升';
  }
  // 差一步就往前一档：距离下一档阈值 1~5 个百分点
  function nearTier(r) {
    const p = r.pct;
    if (p === null || p === undefined || isNaN(p)) return '';
    if (p >= 66 && p <= 70) return '冲优'; // 66~70%，差 1~5 分到优房(71%)
    if (p >= 46 && p <= 50) return '冲良'; // 46~50%，差 1~5 分到良房(51%)
    return '';
  }

  // 链家页面脚本会往表格行前自动插入复选框单元格，导致看板整行右移一列；剔除并隐藏
  function guardTable() {
    const wrap = panel.querySelector('#hz-table-wrap');
    if (!wrap || wrap.__hzGuarded) return;
    wrap.__hzGuarded = true;
    let purges = 0, obs = null;
    const purge = () => {
      const bad = [...wrap.querySelectorAll('tr[data-idx] > td')]
        .filter((td) => td.querySelector('input[type="checkbox"]') && !clean(td.textContent));
      if (!bad.length) return;
      bad.forEach((td) => td.remove());
      if (++purges > 80 && obs) obs.disconnect(); // 防止与页面脚本互相触发
    };
    purge();
    try {
      obs = new MutationObserver(purge);
      obs.observe(wrap, { childList: true, subtree: true });
    } catch (e) {}
  }

  function render() {
    ensurePanel();
    const list = getFiltered();
    const scored = rowsData.filter((r) => r.maintainScore !== null);
    const pcts = rowsData.filter((r) => r.pct !== null);
    const avg = (arr) => arr.length ? (arr.reduce((a, b) => a + b, 0) / arr.length).toFixed(1) : '-';
    const gradeCnt = (g) => rowsData.filter((r) => r.grade === g).length;
    const taskTotal = rowsData.reduce((a, r) => a + (r.unfinished || 0), 0);
    panel.querySelector('#hz-stats').innerHTML = [
      ['房源总数', rowsData.length, '套'],
      ['平均维护度', pcts.length ? avg(pcts.map((r) => r.pct)) + '%' : '-', ''],
      ['平均维护分', scored.length ? avg(scored.map((r) => r.maintainScore)) : '-', '分'],
      ['未完成任务', taskTotal, '项'],
      ['优良中差', `${gradeCnt('优')} / ${gradeCnt('良')} / ${gradeCnt('中')} / ${gradeCnt('差')}`, '']
    ].map(([k, v, unit]) => `<div class="hz-stat"><div class="k">${k}</div><div class="v">${v}<small>${unit}</small></div></div>`).join('');

    // 筛选结果统计：当前维护人/筛选条件下的总套数、优房、良房
    const youCnt = list.filter((r) => tierOf(r) === '优房').length;
    const liangCnt = list.filter((r) => tierOf(r) === '良房').length;
    const nearYou = list.filter((r) => nearTier(r) === '冲优').length;
    const nearLiang = list.filter((r) => nearTier(r) === '冲良').length;
    panel.querySelector('#hz-filter-stats').innerHTML =
      `当前 <b>${list.length}</b> 套 · <span class="hz-t-you">优房 ${youCnt}</span> · <span class="hz-t-liang">良房 ${liangCnt}</span> · 冲优 ${nearYou} · 冲良 ${nearLiang}`;

    // 维护人下拉选项随采集结果更新
    const mSel = panel.querySelector('#hz-filter-maintainer');
    const curM = mSel.value;
    const names = [...new Set(rowsData.map((r) => r.maintainer).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'zh-CN'));
    mSel.innerHTML = '<option value="">全部维护人</option>' +
      names.map((n) => `<option value="${esc(n)}">${esc(n)}</option>`).join('');
    if (names.includes(curM)) mSel.value = curM;

    // 与网页端表头逐列一致
    const columns = [
      ['title', '楼盘名称'], ['layout', '户型'], ['area', '面积'], ['price', '总价'],
      ['unitPrice', '单价'], ['floor', '楼层'], ['orientation', '朝向'], ['visits', '15天带看'],
      ['houseScore', '评分'], ['pct', '维护完成度'], ['listTime', '挂牌'], ['maintainer', '维护人']
    ];
    const head = columns.map(([k, label]) =>
      `<th data-sort="${k}">${label}${sortKey === k ? (sortDesc ? ' ▼' : ' ▲') : ''}</th>`).join('');
    const body = list.length ? list.map((r) => {
      const pctText = r.pct === null ? '-' : r.pct + '%';
      const bar = r.pct === null ? '' : `<div class="hz-barline"><i style="width:${Math.min(100, Math.max(0, r.pct))}%"></i></div>`;
      const linkUrl = r.url || (r.id ? houseUrl(r.id) : '');
      const titleHtml = (linkUrl
        ? `<div class="hz-title"><a href="${esc(linkUrl)}" target="_blank" rel="noopener" style="color:inherit;text-decoration:none" onclick="event.stopPropagation()">${esc(r.title || '-')}</a></div>`
        : `<div class="hz-title">${esc(r.title || '-')}</div>`) +
        (r.id ? `<div class="hz-id"><a href="${esc(houseUrl(r.id))}" target="_blank" rel="noopener" onclick="event.stopPropagation()">${esc(r.id)}</a></div>` : '');
      const maintainerHtml = r.maintainer
        ? `${esc(r.maintainer)}${r.maintainerLevel ? `<span class="hz-grade g-良">${esc(r.maintainerLevel)}</span>` : ''}` : '-';
      const near = nearTier(r);
      const nearCls = near === '冲优' ? 'hz-near-a' : near === '冲良' ? 'hz-near-b' : '';
      const nearTag = near ? `<span class="hz-near-tag">差一步到${near === '冲优' ? '优房' : '良房'}</span>` : '';
      return `<tr data-idx="${r.idx}" class="${r.idx === selectedIdx ? 'hz-sel' : ''} ${nearCls}">
        <td>${titleHtml}</td>
        <td class="hz-num">${esc(r.layout || '-')}</td>
        <td class="hz-num">${esc(r.area || '-')}</td>
        <td class="hz-price">${esc(r.price || '-')}</td>
        <td class="hz-num">${esc(r.unitPrice || '-')}</td>
        <td class="hz-num">${esc(r.floor || '-')}</td>
        <td class="hz-ctr">${esc(r.orientation || '-')}</td>
        <td class="hz-ctr hz-num">${esc(r.visits === '' ? '-' : r.visits)}</td>
        <td class="hz-ctr hz-num">${esc(r.houseScore === '' ? '-' : r.houseScore)}</td>
        <td class="hz-mcell"><span class="hz-num">${pctText}</span>${r.grade ? `<span class="hz-grade g-${esc(r.grade)}">${esc(r.grade)}</span>` : ''}${nearTag}${bar}</td>
        <td class="hz-num">${esc(r.listTime || '-')}</td>
        <td>${maintainerHtml}</td>
      </tr>`;
    }).join('') : `<tr><td colspan="12" class="hz-empty">没有符合条件的房源</td></tr>`;

    const wrap = panel.querySelector('#hz-table-wrap');
    wrap.innerHTML = `<table><thead><tr>${head}</tr></thead><tbody>${body}</tbody></table>`;
    guardTable();
    wrap.querySelectorAll('th[data-sort]').forEach((th) => {
      th.addEventListener('click', () => {
        const k = th.getAttribute('data-sort');
        if (sortKey === k) sortDesc = !sortDesc;
        else { sortKey = k; sortDesc = false; }
        render();
      });
    });
    renderDetail(list);
    panel.querySelector('#hz-count').textContent = `显示 ${list.length} / ${rowsData.length} 套`;
  }

  /* ================= 8. 导出 / 复制 / 自检 ================= */
  // 生成独立离线 HTML 看板：全部采集数据内置，无需登录或联网也能筛选、排序、查看未完成任务
  function buildBoardHTML(data, collectedAt, baseCSS) {
    const meta = esc(metaLine());
    const safeJson = JSON.stringify(data || [])
      .replace(/</g, '\\u003c').replace(/>/g, '\\u003e').replace(/&/g, '\\u0026');
    const safeAt = JSON.stringify(collectedAt || '').replace(/</g, '\\u003c');
    const css = String(baseCSS || '') + [
      'html,body{margin:0;padding:0;background:#eef2f7;}',
      '#hz-maintain-panel{position:relative;right:auto;top:auto;width:100%;height:100vh;display:flex;border-radius:0;}',
      '#hz-maintain-panel .hz-hd{cursor:default;}',
      '#hz-maintain-panel .hz-quick{display:inline-flex;gap:6px;}',
      '#hz-maintain-panel .hz-quick button.on{background:#dbeafe;border-color:#93c5fd;color:#1d4ed8;font-weight:700;}'
    ].join('\n');

    const ui = [
      '<div id="hz-maintain-panel">',
      '  <div class="hz-hd">',
      '    <div class="hz-logo">维</div>',
      '    <div><h2>房源维护度看板<span class="hz-meta">' + meta + '</span></h2><div class="hz-sub">离线看板 · 全部数据已内置 · 点任意一行查看该房源未完成任务</div></div>',
      '    <div id="hz-clock" class="hz-clock"></div>',
      '    <div class="hz-btns">',
      '      <button id="btn-csv">导出 Excel(CSV)</button>',
      '      <button id="btn-print">打印 / 存PDF</button>',
      '    </div>',
      '  </div>',
      '  <div class="hz-stats" id="hz-stats"></div>',
      '  <div class="hz-bar">',
      '    <select id="f-grade"><option value="">全部等级</option><option>优</option><option>良</option><option>中</option><option>差</option></select>',
      '    <select id="f-maintainer"><option value="">全部维护人</option></select>',
      '    <select id="f-near"><option value="">全部房源</option><option value="冲优">一步到优房（66%-70%）</option><option value="冲良">一步到良房（46%-50%）</option><option value="both">一步到优房 + 一步到良房</option></select>',
      '    <input id="f-kw" type="text" placeholder="搜索楼盘 / 编号 / 未完成任务" style="width:190px">',
      '    <label><input type="checkbox" id="f-undone"> 只看有未完成任务</label>',
      '    <div class="hz-quick"><button data-near="冲优">一步到优房</button><button data-near="冲良">一步到良房</button><button data-near="">全部</button></div>',
      '    <div id="hz-filter-stats" class="hz-fstats"></div>',
      '  </div>',
      '  <div class="hz-split">',
      '    <div class="hz-table-wrap" id="hz-table-wrap"></div>',
      '    <div class="hz-detail" id="hz-detail"></div>',
      '  </div>',
      '  <div class="hz-foot"><span id="hz-status">优房≥71% · 良房≥51% · 浅绿差一步到优房 · 浅黄差一步到良房</span><span id="hz-count" style="margin-left:auto"></span></div>',
      '</div>'
    ].join('\n');

    const script = String.raw`
var DATA = BOARD_DATA, AT = BOARD_AT;
var rowsData = DATA.map(function (r, i) { r.idx = i + 1; return r; });
var sortKey = 'pct', sortDesc = false, selectedIdx = null;
var $ = function (id) { return document.getElementById(id); };
function clean(s) { return String(s == null ? '' : s).replace(/\s+/g, ' ').trim(); }
function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]; }); }
function houseUrl(code) { return 'https://house.link.lianjia.com/housedel/view?housedelCode=' + encodeURIComponent(code); }
function tierOf(r) { var p = r.pct; if (p == null || isNaN(p)) return '未知'; if (p >= 71) return '优房'; if (p >= 51) return '良房'; return '待提升'; }
function nearTier(r) { var p = r.pct; if (p == null || isNaN(p)) return ''; if (p >= 66 && p <= 70) return '冲优'; if (p >= 46 && p <= 50) return '冲良'; return ''; }
function parseListTime(s) {
  var t = clean(s); if (!t) return null;
  if (/今天/.test(t)) return 0;
  if (/昨天/.test(t)) return 1;
  var d = t.match(/(\d+)\s*天前/); if (d) return parseInt(d[1], 10);
  var m = t.match(/(\d+)\s*个月前/); if (m) return parseInt(m[1], 10) * 30;
  var dt = t.match(/(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (dt) return Math.floor((Date.now() - new Date(+dt[1], +dt[2] - 1, +dt[3]).getTime()) / 86400000);
  return null;
}
function sortVal(r, key) {
  if (key === 'pct') return r.pct;
  if (key === 'maintainScore') return r.maintainScore;
  if (key === 'unfinished') return r.unfinished;
  if (key === 'listTime') return parseListTime(r.listTime);
  if (['price', 'unitPrice', 'area', 'visits', 'houseScore'].indexOf(key) >= 0) {
    var m = clean(r[key]).match(/\d+(?:\.\d+)?/);
    return m ? parseFloat(m[0]) : null;
  }
  return clean(r[key]);
}
function getFiltered() {
  var g = $('f-grade').value, m = $('f-maintainer').value, nr = $('f-near').value;
  var kw = clean($('f-kw').value).toLowerCase(), onlyUndone = $('f-undone').checked;
  var list = rowsData.filter(function (r) {
    if (g && r.grade !== g) return false;
    if (m && r.maintainer !== m) return false;
    if (nr === 'both' && !nearTier(r)) return false;
    if ((nr === '冲优' || nr === '冲良') && nearTier(r) !== nr) return false;
    if (onlyUndone && !(r.unfinished > 0)) return false;
    if (!kw) return true;
    var hay = (r.title + ' ' + r.id + ' ' + r.grade + ' ' + r.maintainer + ' ' +
      (r.tasks || []).map(function (t) { return t.text; }).join(' ') + ' ' + (r.rawTip || '')).toLowerCase();
    return hay.indexOf(kw) >= 0;
  });
  return list.sort(function (a, b) {
    var vx = sortVal(a, sortKey), vy = sortVal(b, sortKey);
    var nx = typeof vx === 'number', ny = typeof vy === 'number', c;
    if (nx && ny) c = vx - vy;
    else if (nx) c = -1;
    else if (ny) c = 1;
    else c = String(vx).localeCompare(String(vy), 'zh-CN');
    return sortDesc ? -c : c;
  });
}
function renderDetail(list) {
  var box = $('hz-detail');
  var sel = list.filter(function (r) { return r.idx === selectedIdx; })[0] || list[0] || null;
  if (!sel) { box.innerHTML = '<div class="hz-done">点击上方房源行，查看该房源未完成任务</div>'; return; }
  var options = list.map(function (r) {
    return '<option value="' + r.idx + '"' + (r.idx === sel.idx ? ' selected' : '') + '>' +
      esc(r.title || r.id || ('房源' + r.idx)) + (r.unfinished > 0 ? '（未完成' + r.unfinished + '项）' : '') + '</option>';
  }).join('');
  var pill = sel.unfinished > 0
    ? '<span class="hz-pill hz-pill-red">还有 ' + sel.unfinished + ' 个任务未完成</span>'
    : '<span class="hz-pill hz-pill-green">维护任务已全部完成</span>';
  var scorePill = sel.maintainScore != null ? '<span class="hz-pill hz-pill-blue">维护分 ' + sel.maintainScore + '分</span>' : '';
  var near = nearTier(sel);
  var nearPill = near ? '<span class="hz-pill hz-pill-' + (near === '冲优' ? 'green' : 'blue') + '">差一步到' + (near === '冲优' ? '优房' : '良房') + '</span>' : '';
  var content = '';
  if (!sel.tasks || !sel.tasks.length) {
    content = '<div class="hz-done"><b>' + (sel.unfinished > 0 ? '未读取到任务明细' : '全部维护任务已完成') + '</b>' +
      (sel.rawTip ? esc(String(sel.rawTip).slice(0, 200)) : '') + '</div>';
  } else {
    content = '<div class="hz-tasks">' + sel.tasks.map(function (t) {
      var pct = (t.got != null && t.max) ? Math.min(100, Math.round(t.got / t.max * 100)) : 0;
      var done = t.got != null && t.max != null && t.got >= t.max;
      var subsHtml = (t.subs && t.subs.length)
        ? '<div class="hz-subs">' + t.subs.map(function (s) {
            return '<div class="hz-sub"><span>' + esc(s.name) + '</span><span>' + s.got + '分/' + s.max + '分</span></div>';
          }).join('') + '</div>' : '';
      return '<div class="hz-task"><div class="t1"><span class="tn">' + esc(t.name) + '</span>' +
        '<span class="ts"' + (done ? ' style="color:#0e8a4b"' : '') + '>' +
        (t.got != null ? t.got + '分 / ' + t.max + '分' : esc(t.text)) + '</span></div>' +
        '<div class="tp"><i style="width:' + (done ? 100 : Math.max(3, pct)) + '%;' + (done ? 'background:#22c55e' : '') + '"></i></div>' +
        '<div class="td">' + (done ? '已完成' : '待完成 · 还差 ' + (t.max != null && t.got != null ? (t.max - t.got) + ' 分' : '待核实')) + '</div>' +
        subsHtml + '</div>';
    }).join('') + '</div>';
  }
  box.innerHTML = '<div class="hz-dh"><h3>未完成任务明细</h3>' +
    '<span class="hz-who">' + esc(sel.title || sel.id || '房源') +
    (sel.id ? ' · <a href="' + esc(houseUrl(sel.id)) + '" target="_blank" rel="noopener" title="打开房源详情">' + esc(sel.id) + '</a>' : '') +
    '</span>' + scorePill + nearPill + pill +
    '<select id="hz-sel-house" title="切换房源">' + options + '</select></div>' + content;
  $('hz-sel-house').addEventListener('change', function (e) { selectedIdx = Number(e.target.value); render(); });
}
function syncQuick() {
  var v = $('f-near').value;
  var btns = document.querySelectorAll('.hz-quick button');
  for (var i = 0; i < btns.length; i++) {
    var on = btns[i].getAttribute('data-near') === v;
    btns[i].className = on ? 'on' : '';
  }
}
function render() {
  syncQuick();
  var list = getFiltered();
  var scored = rowsData.filter(function (r) { return r.maintainScore != null; });
  var pcts = rowsData.filter(function (r) { return r.pct != null; });
  var avg = function (arr) { return arr.length ? (arr.reduce(function (a, b) { return a + b; }, 0) / arr.length).toFixed(1) : '-'; };
  var gradeCnt = function (g) { return rowsData.filter(function (r) { return r.grade === g; }).length; };
  var taskTotal = rowsData.reduce(function (a, r) { return a + (r.unfinished || 0); }, 0);
  var stats = [
    ['房源总数', rowsData.length, '套'],
    ['平均维护度', pcts.length ? avg(pcts.map(function (r) { return r.pct; })) + '%' : '-', ''],
    ['平均维护分', scored.length ? avg(scored.map(function (r) { return r.maintainScore; })) : '-', '分'],
    ['未完成任务', taskTotal, '项'],
    ['优良中差', gradeCnt('优') + ' / ' + gradeCnt('良') + ' / ' + gradeCnt('中') + ' / ' + gradeCnt('差'), '']
  ];
  $('hz-stats').innerHTML = stats.map(function (s) {
    return '<div class="hz-stat"><div class="k">' + s[0] + '</div><div class="v">' + s[1] + '<small>' + s[2] + '</small></div></div>';
  }).join('');
  var youCnt = list.filter(function (r) { return tierOf(r) === '优房'; }).length;
  var liangCnt = list.filter(function (r) { return tierOf(r) === '良房'; }).length;
  var nearYou = list.filter(function (r) { return nearTier(r) === '冲优'; }).length;
  var nearLiang = list.filter(function (r) { return nearTier(r) === '冲良'; }).length;
  $('hz-filter-stats').innerHTML = '当前 <b>' + list.length + '</b> 套 · <span class="hz-t-you">优房 ' + youCnt +
    '</span> · <span class="hz-t-liang">良房 ' + liangCnt + '</span> · 冲优 ' + nearYou + ' · 冲良 ' + nearLiang;

  var mSel = $('f-maintainer'), curM = mSel.value;
  var names = [];
  rowsData.forEach(function (r) { if (r.maintainer && names.indexOf(r.maintainer) < 0) names.push(r.maintainer); });
  names.sort(function (a, b) { return a.localeCompare(b, 'zh-CN'); });
  mSel.innerHTML = '<option value="">全部维护人</option>' + names.map(function (n) {
    return '<option value="' + esc(n) + '">' + esc(n) + '</option>';
  }).join('');
  if (names.indexOf(curM) >= 0) mSel.value = curM;

  var columns = [
    ['title', '楼盘名称'], ['layout', '户型'], ['area', '面积'], ['price', '总价'],
    ['unitPrice', '单价'], ['floor', '楼层'], ['orientation', '朝向'], ['visits', '15天带看'],
    ['houseScore', '评分'], ['pct', '维护完成度'], ['listTime', '挂牌'], ['maintainer', '维护人']
  ];
  var head = columns.map(function (c) {
    return '<th data-sort="' + c[0] + '">' + c[1] + (sortKey === c[0] ? (sortDesc ? ' ▼' : ' ▲') : '') + '</th>';
  }).join('');
  var body = list.length ? list.map(function (r) {
    var pctText = r.pct == null ? '-' : r.pct + '%';
    var bar = r.pct == null ? '' : '<div class="hz-barline"><i style="width:' + Math.min(100, Math.max(0, r.pct)) + '%"></i></div>';
    var linkUrl = r.url || (r.id ? houseUrl(r.id) : '');
    var titleHtml = (linkUrl
      ? '<div class="hz-title"><a href="' + esc(linkUrl) + '" target="_blank" rel="noopener" style="color:inherit;text-decoration:none" onclick="event.stopPropagation()">' + esc(r.title || '-') + '</a></div>'
      : '<div class="hz-title">' + esc(r.title || '-') + '</div>') +
      (r.id ? '<div class="hz-id"><a href="' + esc(houseUrl(r.id)) + '" target="_blank" rel="noopener" onclick="event.stopPropagation()">' + esc(r.id) + '</a></div>' : '');
    var maintainerHtml = r.maintainer ? esc(r.maintainer) + (r.maintainerLevel ? '<span class="hz-grade g-良">' + esc(r.maintainerLevel) + '</span>' : '') : '-';
    var near = nearTier(r);
    var nearCls = near === '冲优' ? 'hz-near-a' : near === '冲良' ? 'hz-near-b' : '';
    var nearTag = near ? '<span class="hz-near-tag">差一步到' + (near === '冲优' ? '优房' : '良房') + '</span>' : '';
    return '<tr data-idx="' + r.idx + '" class="' + (r.idx === selectedIdx ? 'hz-sel' : '') + ' ' + nearCls + '">' +
      '<td>' + titleHtml + '</td><td class="hz-num">' + esc(r.layout || '-') + '</td>' +
      '<td class="hz-num">' + esc(r.area || '-') + '</td><td class="hz-price">' + esc(r.price || '-') + '</td>' +
      '<td class="hz-num">' + esc(r.unitPrice || '-') + '</td><td class="hz-num">' + esc(r.floor || '-') + '</td>' +
      '<td class="hz-ctr">' + esc(r.orientation || '-') + '</td><td class="hz-ctr hz-num">' + esc(r.visits === '' ? '-' : r.visits) + '</td>' +
      '<td class="hz-ctr hz-num">' + esc(r.houseScore === '' ? '-' : r.houseScore) + '</td>' +
      '<td class="hz-mcell"><span class="hz-num">' + pctText + '</span>' + (r.grade ? '<span class="hz-grade g-' + esc(r.grade) + '">' + esc(r.grade) + '</span>' : '') + nearTag + bar + '</td>' +
      '<td class="hz-num">' + esc(r.listTime || '-') + '</td><td>' + maintainerHtml + '</td></tr>';
  }).join('') : '<tr><td colspan="12" class="hz-empty">没有符合条件的房源</td></tr>';
  $('hz-table-wrap').innerHTML = '<table><thead><tr>' + head + '</tr></thead><tbody>' + body + '</tbody></table>';
  var ths = document.querySelectorAll('#hz-table-wrap th[data-sort]');
  for (var i = 0; i < ths.length; i++) {
    ths[i].addEventListener('click', function () {
      var k = this.getAttribute('data-sort');
      if (sortKey === k) sortDesc = !sortDesc; else { sortKey = k; sortDesc = false; }
      render();
    });
  }
  var trs = document.querySelectorAll('#hz-table-wrap tbody tr[data-idx]');
  for (var j = 0; j < trs.length; j++) {
    trs[j].addEventListener('click', function () { selectedIdx = Number(this.getAttribute('data-idx')); render(); });
  }
  renderDetail(list);
  $('hz-count').textContent = '显示 ' + list.length + ' / ' + rowsData.length + ' 套';
}
function csvCell(v) { return '"' + String(v == null ? '' : v).replace(/"/g, '""') + '"'; }
function exportCSV() {
  var rows = [['楼盘名称', '户型', '面积', '总价', '单价', '楼层', '朝向', '15天带看', '评分', '维护完成度', '挂牌', '维护人',
    '房源编号', '等级', '目标档(≥71优房/≥51良房)', '临界提示', '维护分', '未完成任务明细']].concat(
    getFiltered().map(function (r) {
      return [r.title, r.layout, r.area, r.price, r.unitPrice, r.floor, r.orientation, r.visits, r.houseScore,
        r.pct == null ? '' : r.pct + '%', r.listTime, r.maintainer, r.id, r.grade, tierOf(r),
        nearTier(r) === '冲优' ? '差一步到优房' : nearTier(r) === '冲良' ? '差一步到良房' : '',
        r.maintainScore == null ? '' : r.maintainScore + '分',
        (r.tasks || []).map(function (t) { return t.text; }).join('；') || (r.rawTip || '')];
    })
  );
  var csv = '\uFEFF' + rows.map(function (row) { return row.map(csvCell).join(','); }).join('\r\n');
  var a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob([csv], { type: 'text/csv;charset=utf-8;' }));
  a.download = '房源维护度看板.csv';
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(function () { URL.revokeObjectURL(a.href); }, 3000);
}
$('hz-clock').textContent = '采集于 ' + AT;
$('f-grade').addEventListener('change', render);
$('f-maintainer').addEventListener('change', render);
$('f-near').addEventListener('change', render);
$('f-kw').addEventListener('input', render);
$('f-undone').addEventListener('change', render);
$('btn-csv').addEventListener('click', exportCSV);
$('btn-print').addEventListener('click', function () { window.print(); });
var qbtns = document.querySelectorAll('.hz-quick button');
for (var q = 0; q < qbtns.length; q++) {
  qbtns[q].addEventListener('click', function () {
    $('f-near').value = this.getAttribute('data-near');
    render();
  });
}
if (rowsData.length) selectedIdx = (rowsData.filter(function (r) { return r.unfinished > 0; })[0] || rowsData[0]).idx;
render();
`;

    return '<!doctype html>\n<html lang="zh-CN">\n<head>\n<meta charset="utf-8">\n' +
      '<meta name="viewport" content="width=device-width,initial-scale=1">\n' +
      '<title>房源维护度看板 · ' + meta + '</title>\n' +
      '<style>' + css + '</style>\n</head>\n<body>\n' + ui + '\n' +
      '<script>const BOARD_DATA=' + safeJson + ';const BOARD_AT=' + safeAt + ';\n' + script + '\n<' + '/script>\n</body>\n</html>';
  }

  function exportHTML() {
    if (!rowsData.length) { setStatus('请先采集数据再导出看板'); return; }
    const styleEl = panel && panel.querySelector('style');
    const html = buildBoardHTML(rowsData, collectedAt || formatCollectedAt(), styleEl ? styleEl.textContent : '');
    const a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([html], { type: 'text/html;charset=utf-8' }));
    const d = new Date();
    const p = (n) => String(n).padStart(2, '0');
    a.download = `房源维护度看板_${d.getFullYear()}${p(d.getMonth() + 1)}${p(d.getDate())}_${p(d.getHours())}${p(d.getMinutes())}.html`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 3000);
    setStatus(`已导出离线看板 HTML，内置全部 ${rowsData.length} 套房源数据`);
  }

  function csvCell(v) { return '"' + String(v == null ? '' : v).replace(/"/g, '""') + '"'; }
  function tableRows() {
    return [['楼盘名称', '户型', '面积', '总价', '单价', '楼层', '朝向', '15天带看', '评分', '维护完成度', '挂牌', '维护人',
      '房源编号', '等级', '目标档(≥71优房/≥51良房)', '临界提示', '维护分', '未完成任务明细']].concat(
      getFiltered().map((r) => [r.title, r.layout, r.area, r.price, r.unitPrice, r.floor, r.orientation,
        r.visits, r.houseScore, r.pct === null ? '' : r.pct + '%', r.listTime, r.maintainer,
        r.id, r.grade, tierOf(r), nearTier(r) === '冲优' ? '差一步到优房' : nearTier(r) === '冲良' ? '差一步到良房' : '',
        r.maintainScore === null ? '' : r.maintainScore + '分',
        r.tasks.map((t) => t.text).join('；') || (r.rawTip || '')])
    );
  }
  function exportCSV() {
    if (!rowsData.length) { setStatus('请先采集数据'); return; }
    const csv = '\uFEFF' + tableRows().map((row) => row.map(csvCell).join(',')).join('\r\n');
    const a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([csv], { type: 'text/csv;charset=utf-8;' }));
    const d = new Date();
    a.download = `房源维护度看板_${d.getFullYear()}${String(d.getMonth() + 1).padStart(2, '0')}${String(d.getDate()).padStart(2, '0')}.csv`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 3000);
    setStatus('已导出 CSV，可直接用 Excel 打开');
  }
  function copyTSV() {
    if (!rowsData.length) { setStatus('请先采集数据'); return; }
    const tsv = tableRows().map((row) => row.map((c) => String(c == null ? '' : c).replace(/\t|\n/g, ' ')).join('\t')).join('\n');
    const done = () => setStatus('已复制表格，可直接粘贴到 Excel / 腾讯文档');
    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(tsv).then(done).catch(() => fallbackCopy(tsv, done));
    } else fallbackCopy(tsv, done);
  }
  function fallbackCopy(text, done) {
    const ta = document.createElement('textarea');
    ta.value = text;
    ta.style.position = 'fixed'; ta.style.left = '-9999px';
    document.body.appendChild(ta);
    ta.select();
    try { document.execCommand('copy'); done(); } catch (e) { setStatus('复制失败，请用导出 CSV'); }
    ta.remove();
  }
  function showDiag() {
    const entries = findBadgeEntries();
    const tips = [...document.querySelectorAll('.ked-tooltip')];
    const sample = rowsData[0] || {};
    const info = [
      '房源维护度看板 · 自检报告 · ' + metaLine(),
      '页面地址: ' + location.href,
      '页面筛选: 脚本不自动切换，按当前显示的列表采集',
      '采集时间: ' + (collectedAt || '尚未采集'),
      '接口直取成功累计: ' + apiOkTotal + ' 套',
      '房源数据库缓存: ' + houseDB.size + ' 套（其中有任务明细 ' +
        [...houseDB.values()].filter((r) => r.tasks.length > 0).length + ' 套）',
      '接口返回样例: ' + (apiSample || '尚未请求或请求失败'),
      '网络钩子首条原文: ' + (firstRawSample || '尚未接住页面自身请求'),
      '找到等级标记: ' + entries.length + ' 个',
      '页面 ked-tooltip 元素: ' + tips.length + ' 个',
      'p>strong 悬浮框(按你给的XPath结构): ' + findPortalTips().length + ' 个',
      '坐标一对一匹配成功: ' + matchTipsToEntries(entries, findPortalTips(), new Set()).size + ' 个',
      '悬浮框 strong 路径样例: ' + (findPortalTips()[0] ? getXPath(findPortalTips()[0].strong) : '无'),
      '悬浮框内容样例: ' + (findPortalTips()[0] ? clean(findPortalTips()[0].box.textContent).slice(0, 200) : '无'),
      '标记样例: ' + entries.slice(0, 5).map((e) => clean(e.badge.parentElement ? e.badge.parentElement.textContent : '')).join(' | '),
      '首行原始文本: ' + (entries[0] ? clean(entries[0].row.textContent).slice(0, 300) : '无'),
      '首行解析结果: ' + JSON.stringify(sample, null, 2).slice(0, 800)
    ].join('\n');
    const w = window.open('', '_blank');
    if (w) w.document.write('<h2 style="font:700 18px/1.5 -apple-system,\'Microsoft YaHei\',sans-serif;color:#14263f;margin:0 0 12px">房源维护度看板 · 自检报告<span style="margin-left:10px;font-size:12px;font-weight:500;color:#64748b">' + esc(metaLine()) + '</span></h2><pre style="font:13px/1.6 Consolas,monospace;white-space:pre-wrap">' + esc(info) + '</pre>');
    else setStatus(info.replace(/\n/g, ' | '));
  }

  /* ================= 启动：先装网络钩子，再放悬浮按钮，面板不自动弹出、不自动采集 ================= */
  installNetworkHook();
  ensurePanel();
})();
