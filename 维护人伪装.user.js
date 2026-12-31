// ==UserScript==
// @name         维护人伪装
// @namespace    https://scriptcat.org/author/youzhizhenhao
// @version      1.6.0
// @description  可拖拽悬浮圆球：点「伪装」输入姓名替换维护人显示，球变「恢复」后点击还原；仅改文字，点击仍指向原维护人。
// @author       有你真好
// @match        https://house.link.lianjia.com/housedel/view*
// @grant        GM_getValue
// @grant        GM_setValue
// @grant        window.onurlchange
// @run-at       document-idle
// @updateURL    https://cdn.jsdelivr.net/gh/m16yjq/script@main/维护人伪装.user.js
// @downloadURL  https://cdn.jsdelivr.net/gh/m16yjq/script@main/维护人伪装.user.js
// @noframes
// ==/UserScript==

(function () {
  "use strict";

  // 房源维护人，取 /a 父元素，保留 href 与点击事件
  const MAINTAINER_LINK_XPATH =
    "/html/body/div[1]/div[1]/div/div/div/div/div/div[2]/div[1]/div/div[2]/div[3]/div[5]/span[2]/span[1]/span/div/a";

  // 真实结构：div.house-info > span.label(维护人：) + span > span.holderInfoName > span > div.role-txt > a.post_ulog
  const MAINTAINER_LINK_SELECTORS = [
    ".house-info .holderInfoName .role-txt a.post_ulog",
    ".house-info .holderInfoName a",
  ];

  const FAB_ID = "wb-maint-fab";
  const PANEL_ID = "wb-maint-panel";
  const INPUT_ID = "wb-maint-input";
  const MSG_ID = "wb-maint-msg";
  const POS_KEY = "fabPos";
  const TAG = "[维护人显示替换]";

  function isTargetPage(url) {
    try {
      const u = new URL(url || location.href);
      return (
        u.protocol === "https:" &&
        u.hostname === "house.link.lianjia.com" &&
        u.pathname === "/housedel/view" &&
        Boolean((u.searchParams.get("housedelCode") || "").trim())
      );
    } catch {
      return false;
    }
  }

  // 逐段求值，自动穿透 Shadow DOM；保留原 XPath 的 / 与 // 语义和 [n] 位置谓词
  function xpathNodes(expr) {
    let current = [document];
    const re = /(\/\/|\/)([^/[\]]+(?:\[[^\]]*\])*)/g;
    let match;
    while ((match = re.exec(expr)) !== null) {
      const axis = match[1] === "//" ? "descendant" : "child";
      const step = match[2].trim();
      if (!step) continue;
      const stepExpr = axis + "::" + step;
      const next = [];
      const seen = new Set();
      for (const node of current) {
        const roots = node.shadowRoot ? [node, node.shadowRoot] : [node];
        for (const root of roots) {
          let snapshot;
          try {
            snapshot = document.evaluate(
              stepExpr,
              root,
              null,
              XPathResult.ORDERED_NODE_SNAPSHOT_TYPE,
              null
            );
          } catch {
            continue;
          }
          for (let i = 0; i < snapshot.snapshotLength; i++) {
            const n = snapshot.snapshotItem(i);
            if (!seen.has(n)) {
              seen.add(n);
              next.push(n);
            }
          }
        }
      }
      current = next;
      if (!current.length) break;
    }
    return current;
  }

  // 绝对路径失效时，按页面上的「维护人：」标签找紧跟其后的 <a>
  function findMaintainerByLabel() {
    const result = [];
    if (!document.body) return result;
    const walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);
    let text;
    while ((text = walker.nextNode())) {
      if (!/维护人\s*[:：]\s*$/.test(String(text.nodeValue || ""))) continue;
      let node = text.nextSibling;
      while (node && node.nodeType !== 1) node = node.nextSibling;
      let parent = text.parentElement;
      while (!node && parent) {
        let sib = parent.nextSibling;
        while (sib && sib.nodeType !== 1) sib = sib.nextSibling;
        node = sib;
        parent = parent.parentElement;
      }
      const a =
        node && node.nodeType === 1
          ? node.matches("a")
            ? node
            : node.querySelector("a")
          : null;
      if (a) result.push(a);
    }
    return result;
  }

  function cssMaintainerAnchors() {
    for (const sel of MAINTAINER_LINK_SELECTORS) {
      try {
        const list = Array.from(document.querySelectorAll(sel)).filter(
          (a) => a.textContent && a.textContent.trim()
        );
        if (list.length) return list;
      } catch {
        /* ignore invalid selector */
      }
    }
    return [];
  }

  function getMaintainerAnchors() {
    const css = cssMaintainerAnchors();
    if (css.length) return css;
    const abs = xpathNodes(MAINTAINER_LINK_XPATH);
    if (abs.length) return abs;
    return findMaintainerByLabel();
  }

  // 取 <a> 内内容最长的非空文本节点作为姓名所在节点
  function pickTextNode(anchor) {
    const walker = document.createTreeWalker(anchor, NodeFilter.SHOW_TEXT);
    let best = null;
    let n;
    while ((n = walker.nextNode())) {
      if (n.nodeValue && n.nodeValue.trim()) {
        if (!best || n.nodeValue.trim().length > best.nodeValue.trim().length) best = n;
      }
    }
    return best;
  }

  // ---- 替换 / 恢复 ----
  let enabled = false;
  let appliedName = "";
  const originalByNode = new Map(); // 文本节点 -> 替换前的原始 nodeValue
  const writtenByNode = new Map();  // 文本节点 -> 我们写入的 nodeValue，用于识别页面重渲染

  function applyReplace() {
    if (!enabled || !appliedName) return false;
    const name = appliedName;
    const anchors = getMaintainerAnchors();
    for (const a of anchors) {
      const node = pickTextNode(a);
      if (!node) continue;
      const prevWritten = writtenByNode.get(node);
      if (prevWritten !== undefined && node.nodeValue === prevWritten) continue; // 已是我们写入的值
      if (!writtenByNode.has(node) && node.nodeValue.trim() === name) continue; // 原本就叫这个名
      if (!originalByNode.has(node) || node.nodeValue !== prevWritten) {
        originalByNode.set(node, node.nodeValue); // 首次记录原文，或页面重写后更新原文
      }
      const raw = node.nodeValue;
      node.nodeValue = raw.match(/^\s*/)[0] + name + raw.match(/\s*$/)[0];
      writtenByNode.set(node, node.nodeValue);
      console.log(
        TAG,
        "已替换维护人显示:",
        originalByNode.get(node).trim(),
        "->",
        name,
        "| href 保持:",
        a.getAttribute("href")
      );
    }
    return anchors.length > 0;
  }

  function restore() {
    enabled = false;
    for (const [node, original] of originalByNode) {
      if (node.isConnected) node.nodeValue = original;
    }
    originalByNode.clear();
    writtenByNode.clear();
    appliedName = "";
    console.log(TAG, "已恢复维护人原始显示");
  }

  function logDiagnostics() {
    const cssAnchors = cssMaintainerAnchors();
    const absAnchors = xpathNodes(MAINTAINER_LINK_XPATH);
    const labelAnchors = findMaintainerByLabel();
    const used = cssAnchors.length ? cssAnchors : absAnchors.length ? absAnchors : labelAnchors;
    console.log(
      TAG,
      "CSS定位命中:",
      cssAnchors.length,
      "| 绝对XPath命中:",
      absAnchors.length,
      "| 标签兜底命中:",
      labelAnchors.length,
      "| 使用节点:",
      used.map((a) => a.outerHTML.slice(0, 220))
    );
  }

  // ---- 可拖拽悬浮圆球 ----
  let fab = null;
  let dragging = false;
  let moved = false;
  let startX = 0;
  let startY = 0;
  let startLeft = 0;
  let startTop = 0;
  const FAB_SIZE = 46;

  function clampPos(x, y) {
    const w = (fab && fab.offsetWidth) || FAB_SIZE;
    const h = (fab && fab.offsetHeight) || FAB_SIZE;
    return {
      x: Math.max(0, Math.min(x, Math.max(0, window.innerWidth - w))),
      y: Math.max(0, Math.min(y, Math.max(0, window.innerHeight - h))),
    };
  }

  function setFabPos(x, y) {
    const p = clampPos(x, y);
    fab.style.left = p.x + "px";
    fab.style.top = p.y + "px";
    fab.style.right = "auto";
    fab.style.bottom = "auto";
  }

  function restoreSavedPos() {
    try {
      const pos = JSON.parse(String(GM_getValue(POS_KEY, "") || ""));
      if (pos && Number.isFinite(pos.left) && Number.isFinite(pos.top)) {
        setFabPos(pos.left, pos.top);
      }
    } catch {
      /* no saved position */
    }
  }

  function savePos() {
    if (!fab || !fab.style.left) return;
    const rect = fab.getBoundingClientRect();
    GM_setValue(POS_KEY, JSON.stringify({ left: Math.round(rect.left), top: Math.round(rect.top) }));
  }

  function refreshFab() {
    if (!fab) return;
    fab.textContent = enabled ? "恢复" : "伪装";
    fab.style.background = enabled ? "#16a34a" : "#2563eb";
    fab.title = enabled
      ? "当前显示为：" + appliedName + "，点击恢复原始维护人"
      : "点击输入姓名，替换维护人显示（点击链接仍指向原维护人）";
  }

  function onFabClick() {
    if (enabled) {
      restore();
      closePanel();
      refreshFab();
      return;
    }
    logDiagnostics();
    openPanel();
  }

  function ensureFab() {
    if (fab && fab.isConnected) return;
    const host = document.body || document.documentElement;
    if (!host) return;
    if (!fab) {
      fab = document.createElement("button");
      fab.type = "button";
      fab.id = FAB_ID;
      Object.assign(fab.style, {
        position: "fixed",
        right: "24px",
        bottom: "60px",
        zIndex: "2147483647",
        width: FAB_SIZE + "px",
        height: FAB_SIZE + "px",
        padding: "0",
        border: "none",
        borderRadius: "50%",
        background: "#2563eb",
        color: "#fff",
        fontSize: "13px",
        fontWeight: "600",
        lineHeight: "1",
        fontFamily: "system-ui, -apple-system, 'Microsoft YaHei', sans-serif",
        display: "flex",
        alignItems: "center",
        justifyContent: "center",
        boxShadow: "0 4px 14px rgba(0,0,0,0.32)",
        userSelect: "none",
        touchAction: "none",
        cursor: "pointer",
      });

      fab.addEventListener("pointerdown", (ev) => {
        if (ev.button !== 0 && ev.pointerType === "mouse") return;
        ev.preventDefault();
        dragging = true;
        moved = false;
        startX = ev.clientX;
        startY = ev.clientY;
        const rect = fab.getBoundingClientRect();
        startLeft = rect.left;
        startTop = rect.top;
        try {
          fab.setPointerCapture(ev.pointerId);
        } catch {
          /* ignore */
        }
      });

      fab.addEventListener("pointermove", (ev) => {
        if (!dragging) return;
        const dx = ev.clientX - startX;
        const dy = ev.clientY - startY;
        if (!moved && Math.abs(dx) + Math.abs(dy) > 4) moved = true;
        if (moved) {
          ev.preventDefault();
          setFabPos(startLeft + dx, startTop + dy);
        }
      });

      const endDrag = (ev) => {
        if (!dragging) return;
        dragging = false;
        try {
          fab.releasePointerCapture(ev.pointerId);
        } catch {
          /* ignore */
        }
        if (moved) savePos();
        else onFabClick();
      };
      fab.addEventListener("pointerup", endDrag);
      fab.addEventListener("pointercancel", (ev) => {
        if (!dragging) return;
        dragging = false;
        moved = false;
        try {
          fab.releasePointerCapture(ev.pointerId);
        } catch {
          /* ignore */
        }
      });

      host.appendChild(fab);
      restoreSavedPos();
    } else {
      host.appendChild(fab);
    }
    refreshFab();
  }

  // ---- 输入弹窗 ----
  let panel = null;

  function ensurePanel() {
    if (panel && panel.isConnected) return panel;
    const host = document.body || document.documentElement;
    panel = document.createElement("div");
    panel.id = PANEL_ID;
    Object.assign(panel.style, {
      position: "fixed",
      left: "0px",
      top: "0px",
      zIndex: "2147483647",
      width: "280px",
      padding: "16px",
      background: "#fff",
      color: "#111827",
      borderRadius: "12px",
      boxShadow: "0 10px 30px rgba(0,0,0,0.28)",
      fontFamily: "system-ui, -apple-system, 'Microsoft YaHei', sans-serif",
      fontSize: "14px",
      boxSizing: "border-box",
    });
    panel.innerHTML =
      '<div style="font-weight:600;margin-bottom:10px;">把维护人显示为</div>' +
      '<input id="' + INPUT_ID + '" type="text" placeholder="输入要显示的姓名" ' +
      'style="width:100%;box-sizing:border-box;padding:8px 10px;border:1px solid #cbd5e1;border-radius:8px;font-size:14px;outline:none;" />' +
      '<div style="display:flex;gap:8px;margin-top:12px;">' +
      '<button type="button" data-act="ok" style="flex:1;padding:8px 10px;border:none;border-radius:8px;background:#2563eb;color:#fff;font-size:14px;font-weight:600;cursor:pointer;">确认替换</button>' +
      '<button type="button" data-act="cancel" style="padding:8px 10px;border:1px solid #cbd5e1;border-radius:8px;background:#fff;color:#374151;font-size:14px;cursor:pointer;">取消</button>' +
      "</div>" +
      '<div id="' + MSG_ID + '" style="margin-top:8px;font-size:12px;color:#dc2626;min-height:16px;"></div>';

    const input = panel.querySelector("#" + INPUT_ID);
    const msg = panel.querySelector("#" + MSG_ID);
    const setMsg = (t) => {
      msg.textContent = t || "";
    };

    input.addEventListener("keydown", (ev) => {
      if (ev.key === "Enter") {
        ev.preventDefault();
        confirmReplace();
      } else if (ev.key === "Escape") {
        ev.preventDefault();
        closePanel();
      }
    });
    panel.addEventListener("pointerdown", (ev) => ev.stopPropagation());
    panel.addEventListener("click", (ev) => {
      ev.stopPropagation();
      const t = ev.target;
      const act = t && t.getAttribute && t.getAttribute("data-act");
      if (act === "ok") confirmReplace();
      else if (act === "cancel") closePanel();
    });
    host.appendChild(panel);
    panel.__setMsg = setMsg;
    return panel;
  }

  function positionPanel() {
    if (!panel || !fab) return;
    const r = fab.getBoundingClientRect();
    const pw = panel.offsetWidth || 280;
    const ph = panel.offsetHeight || 130;
    let left = Math.min(Math.max(8, r.left), Math.max(8, window.innerWidth - pw - 8));
    let top = r.top - ph - 10;
    if (top < 8) top = Math.min(Math.max(8, window.innerHeight - ph - 8), r.bottom + 10);
    panel.style.left = left + "px";
    panel.style.top = top + "px";
    panel.style.right = "auto";
    panel.style.bottom = "auto";
  }

  function openPanel() {
    const p = ensurePanel();
    p.style.display = "";
    const input = p.querySelector("#" + INPUT_ID);
    const last = String(GM_getValue("lastName", "") || "");
    input.value = enabled ? appliedName : last;
    p.__setMsg("");
    positionPanel();
    setTimeout(() => {
      input.focus();
      input.select();
    }, 0);
  }

  function closePanel() {
    if (panel && panel.isConnected) panel.style.display = "none";
  }

  function confirmReplace() {
    const p = ensurePanel();
    const input = p.querySelector("#" + INPUT_ID);
    const msg = (t) => (p.__setMsg ? p.__setMsg(t) : null);
    const name = String(input.value || "").trim();
    if (!name) {
      msg("请输入要显示的姓名");
      input.focus();
      return;
    }
    logDiagnostics();
    const anchors = getMaintainerAnchors();
    if (!anchors.length) {
      msg("未找到维护人节点，请看 F12 控制台日志");
      return;
    }
    GM_setValue("lastName", name);
    enabled = true;
    appliedName = name;
    originalByNode.clear();
    writtenByNode.clear();
    applyReplace();
    closePanel();
    refreshFab();
  }

  let timer = null;
  function scheduleWork(delay) {
    if (timer !== null) return;
    timer = setTimeout(() => {
      timer = null;
      ensureFab();
      if (enabled) applyReplace();
    }, delay === undefined ? 100 : delay);
  }

  if (!isTargetPage()) return;

  ensureFab();

  // 点击弹窗外部关闭
  document.addEventListener(
    "pointerdown",
    (ev) => {
      if (!panel || panel.style.display === "none") return;
      if (panel.contains(ev.target)) return;
      if (fab && fab.contains(ev.target)) return;
      closePanel();
    },
    true
  );

  window.addEventListener("resize", () => {
    if (!fab || !fab.style.left) return;
    const rect = fab.getBoundingClientRect();
    setFabPos(rect.left, rect.top);
  });

  // 页面异步渲染 / Vue、React 重新渲染后：按钮掉了补回，开启状态下补写显示
  const observer = new MutationObserver(() => {
    if (enabled || !fab || !fab.isConnected) scheduleWork(100);
  });
  observer.observe(document.documentElement, {
    childList: true,
    subtree: true,
    characterData: true,
  });

  // 单页应用切换房源：恢复原名并复位按钮
  window.addEventListener("urlchange", (e) => {
    if (!isTargetPage(e && e.url)) {
      if (fab) fab.style.display = "none";
      closePanel();
      return;
    }
    if (fab) fab.style.display = "";
    if (enabled) {
      restore();
      refreshFab();
    }
    closePanel();
    scheduleWork(50);
  });
})();
