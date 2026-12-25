// ==UserScript==
// @name         AI小客
// @namespace    https://ke.link.lianjia.com/userscripts/customer-research-entry
// @version      1.3.1
// @description  客户详情页自动显示【客户研究室｜洞察客户本质需求 · 去研客】，点击直达 AI小客；已有可见原生入口时不重复添加
// @author       有你真好
// @match        https://ke.link.lianjia.com/*
// @grant        none
// @noframes
// @run-at       document-idle
// @updateURL    https://raw.githubusercontent.com/m16yjq/script/main/AI小客.user.js
// @downloadURL  https://raw.githubusercontent.com/m16yjq/script/main/AI小客.user.js
// ==/UserScript==

(function () {
  "use strict";

  var STAR = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAADMAAAAzCAYAAAA6oTAqAAAAAXNSR0IArs4c6QAAAERlWElmTU0AKgAAAAgAAYdpAAQAAAABAAAAGgAAAAAAA6ABAAMAAAABAAEAAKACAAQAAAABAAAAM6ADAAQAAAABAAAAMwAAAADPDU1YAAAFCUlEQVRoBe1ZQWsbRxR+b1YtMeSgHHvbn6D+Aym1IaQUVCgh9KQe0tL0kC3ExyD5Eh98kH0LBBrllkJoXHoJxI33H9j/QLq0oYFiNU0sR7ua1zer3dHuWrvalVbgBo2J583sezPvm2/emxkHYFVWK7BagdUKXJQVoGt1kzauV+bxpzSP0TJtRgY1hTsyeY5a3nlEXoOl6wuoAlGFqtVy3rkuFJj3N262iMBkEGUQH7UvFBi6nn3vDxoNUyI2AX0IRA2qrlfzAFoaM8PPv7DkiI5ofbZDJ7dvVySIQ89xCrmP+Iiqn9VDPaniUsBQvV4WwKusllmKR2ke/H33roUojgi97eWZTPTJBMRndHW9NelLlpYCZiiFxQvMAUzqx6TqRiPuwp/379f/aja7hCIaG2FmAiOCJtU2urNYKhyMYgUF3An88GoEZilaEPEYAe0gRPTXcx3BF+oBCP6XXBJNk03Svwy+utEyHLeJrgvCdQAdF5BTFBB+g/aLTtz6xNqs4PDsWWnwzjROB1B6dwrGYAAoZaDa51TNtr/vBx1JdaHMUKNRFsSs6CXSgoqFc+wop67s7hyTdGrs8LHnZMiEjXpApU+zAFG2hYI5OxtaHMhlDhS/aIHb02NHKV558KBnAH2JBMyCb6oqMmpoP++FelLFwsAoVghxHCuR1Q3Nn8CO0ljrdHog5ZZmFWErDxA1RmFgTl1pcWxwBuMSXl2vI/iVzI7SuPT051227bPYx5cHLdWXpxQCRp3efB4wKz4lmhktTHxKYWesRHsocGawTwacSIWAkWCos4JZ8SnRzGhhMqOKnavrrVBHRCy5ogMGbkU6MzamLF1GS1/t32+/a3P6tbxU7HAq9lIyp2NOyZHUHB9WxcQcWyk+TLg9N5gTyzJx6BwKxzUFA4iAUWdL/JwJzxrICPsgXT5DbBUnC5fcYE5arbJ889ZiAPyI8pkInPdqhxkJmFE166hDM7n0OdQUS7vJKtm+5ALz+t69hjF0muAyG4HjXM/NTNRHm0OO0/GBHe3O3soE5tX2tineO210h/UxCAbggYgzkyNmknxE2OWtx6Dyb72Z2eyP7e0WjEZdvsvX4/N7m2faDprWFzdOahNYgKUuZzwrSSWpPxXMq52dKgrR1OdHbBSP1gi3fkP3aSFmObOprkRtql4zZ2qGFFLBfLK5aY+krCGQHbLR4nlmfEo0M1rQNpkExA7fsvmC+byXSd9Xyrx0r1utCrlu3XBGd9B1ysXHDN+QOauBNOy8IALAmcEEBuPU/KbBf9tiUOOstmA2s/kq9Bhfnn/rBHNmrXODCQ/8z/c/WDhy2+EMx6xlPGfGTBQBIvBpITBqkLe3blXAlUf5bgDq0ZXvrRI4nFanJoA0w+Db5YcPj/mV+GPQ9upZS+Q9g/MFd2T8hMbCYNS4lzs/7bL/PT1HWhLjTLXIKa/nmCIUAkaNiyN+JWZ5z0jYm+JHIV2zNkSuSQY3v+4GGS7h1mzj4UEt16A5lAtjxp+T2eGStER8kfT1llIVDEbanpfTY4YPw/lvxFnQFwpm7cmTHhJfRTQzWlBs/ZrFoUV0CgWjHJEjfr9rZrTQ52t9ZxFHs9gWDmZtn9mJX0wR9uZ5n2QBENYpHIwanCQ+Dk/CrCz8JI6Ml9BYCpiPf/ulw9HSU4GCCBz4+V+NCf6mdi8FjDcj0RZzxHgMrj+Aov6v5gOAsYKwWoHVCvwfVuA/5ztVCtBXIaUAAAAASUVORK5CYII=";
  var ARROW = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACQAAAAkCAYAAADhAJiYAAAAAXNSR0IArs4c6QAAAERlWElmTU0AKgAAAAgAAYdpAAQAAAABAAAAGgAAAAAAA6ABAAMAAAABAAEAAKACAAQAAAABAAAAJKADAAQAAAABAAAAJAAAAAAqDuP8AAABIklEQVRYCe3WzQ2CMBgG4K8aD9706k/iCCa6h27gCjqBOoGO4AiyBxpHMFG44s2D0ep7aEIMBL7ChwfbCwH68/AWWohccQm4BP4sAZXnecP+aKpeNNE18jqXwz5PG9s6maBoMGzdH/XIDKCVWnev/sqcl32scTtUWi+D3vh3oPb5dEMqcbgkKnPKDASpAGLOcZSYvtwgAKpAsUBVoNggaZQVSBJlDZJCFQKloZqNZxvLBe5zC3th5A7ArV8IlLQMEKmFbTrAW4OSMFgoO4G/5aYSr2/1DqVhyth02SBJDJJigaQxLFAVmNygsDuef/b2DRqYIrHTo+/MKfv+Y0QjKQz6Zn/2khiAMhNCJfzkk6bZS2uvFxx3uOaKS8Al4BIoKYE39xue6VpVVCkAAAAASUVORK5CYII=";

  var ID = "yanke-entry-root";
  var USER_XPATH = '//*[@id="root"]/div/div/div/div[2]/div[2]/div/div[3]/div';

  var style = document.createElement("style");
  style.textContent =
    ".customer-research-entry{display:flex;align-items:center;gap:6px;margin:8px 0;padding:8px 12px;border-radius:8px;border:1px solid #ffe4e6;background:linear-gradient(90deg,#fff3f4,#fffafa);cursor:pointer;font-size:12px;color:#222}" +
    ".customer-research-entry:hover{background:#ffecee}" +
    ".customer-research-entry__star{width:16px;height:16px}" +
    ".customer-research-entry__title{flex:1}" +
    ".customer-research-entry__action{color:#ff3b4e;font-weight:600;white-space:nowrap}" +
    ".customer-research-entry__arrow{width:14px;height:14px;vertical-align:-2px}" +
    ".yanke-float-btn{position:fixed;right:56px;bottom:120px;z-index:9999;padding:10px 14px;border-radius:20px;background:#ff3b4e;color:#fff;font-size:13px;font-weight:600;box-shadow:0 4px 14px rgba(0,0,0,.18);cursor:pointer}";
  (document.head || document.documentElement).appendChild(style);

  function txt(el) { return (el.textContent || "").replace(/\s+/g, ""); }
  function find(selector, text) {
    return Array.prototype.find.call(document.querySelectorAll(selector), function (el) {
      return txt(el) === text;
    });
  }
  function row(el) {
    var p = el.parentElement;
    return p && txt(p).length <= 24 ? p : el;
  }
  function visible(el) {
    var s = getComputedStyle(el);
    return s.display !== "none" && s.visibility !== "hidden" && el.offsetWidth > 0 && el.offsetHeight > 0;
  }
  function nativeVisible() {
    return !!Array.prototype.find.call(
      document.querySelectorAll(".customer-baseinfo-research-entry, .customer-research-entry"),
      visible
    );
  }
  function removeInjected() {
    var el = document.getElementById(ID);
    if (el) el.remove();
  }

  function openYanke() {
    var q = new URLSearchParams(location.search);
    var id = q.get("customerId");
    if (!id) return;
    var p = new URLSearchParams({ customerId: id, research: "1" });
    var name = q.get("customerName");
    var focus = find("button", "重点关注");
    if (!name && focus) {
      var leaves = row(focus).querySelectorAll("*");
      for (var i = 0; i < leaves.length; i++) {
        if (leaves[i].children.length === 0) {
          var t = leaves[i].textContent.trim();
          if (t && t !== "重点关注" && !/^\d+$/.test(t)) { name = t; break; }
        }
      }
    }
    if (name) p.set("customerName", name);
    location.href = "/customer-infrastructure/customer/page/xiaoke?" + p.toString();
  }

  function bind(btn) {
    btn.addEventListener("click", openYanke);
    btn.addEventListener("keydown", function (e) {
      if (e.key === "Enter" || e.key === " ") { e.preventDefault(); openYanke(); }
    });
  }

  function build(floating) {
    var wrap = document.createElement("div");
    wrap.id = ID;
    if (floating) {
      wrap.className = "yanke-float-btn";
      wrap.textContent = "去研客";
    } else {
      wrap.className = "customer-baseinfo-research-entry";
      wrap.innerHTML =
        '<div class="customer-research-entry" role="button" tabindex="0">' +
        '<img class="customer-research-entry__star" src="' + STAR + '">' +
        '<span class="customer-research-entry__title">客户研究室｜洞察客户本质需求</span>' +
        '<span class="customer-research-entry__action">去研客<img class="customer-research-entry__arrow" src="' + ARROW + '"></span>' +
        '</div>';
    }
    bind(floating ? wrap : wrap.firstChild);
    return wrap;
  }

  function inject() {
    if (!location.pathname.includes("/customer/page/valid/detail") || nativeVisible()) {
      removeInjected();
      return;
    }
    if (document.getElementById(ID)) return;

    var entry = build(false);
    var xnode = null;
    try {
      xnode = document.evaluate(USER_XPATH, document, null, XPathResult.FIRST_ORDERED_NODE_TYPE, null).singleNodeValue;
    } catch (e) {}

    if (xnode && xnode === document.body) xnode = null;
    if (xnode && (xnode.classList.contains("customer-baseinfo-research-entry") ||
                  xnode.querySelector(".customer-research-entry"))) {
      // XPath 命中的就是入口本身：插在它前面
      xnode.parentNode.insertBefore(entry, xnode);
    } else if (xnode && xnode.parentNode) {
      // XPath 命中容器：放到容器最前面，保证可见
      xnode.insertBefore(entry, xnode.firstChild);
    } else {
      var tag = find("span,div", "线上客户");
      var info = find("span,div,h1,h2,h3", "客户信息");
      var focus = find("button", "重点关注");
      var anchor = tag ? { el: row(tag), after: true }
        : info ? { el: row(info), after: false }
        : focus ? { el: row(focus), after: true } : null;
      if (anchor && anchor.el.parentNode) {
        anchor.el.parentNode.insertBefore(entry, anchor.after ? anchor.el.nextSibling : anchor.el);
      } else {
        // 兜底：右下角浮动按钮
        document.body.appendChild(build(true));
      }
    }
  }

  inject();
  setInterval(inject, 1000);
})();
