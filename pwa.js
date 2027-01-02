/* 모두닷 서비스 공통 스크립트 — 헤더 내비게이션 + 서비스 워커 등록
 *
 *  - 헤더: '전체 도구 ▾' 드롭다운과 모바일 ≡ 시트(details.nav-more)를 여닫고, 한 번에 하나만
 *    열리게 하며 바깥 클릭·Escape 로 닫습니다. (모든 페이지가 pwa.js 를 불러옵니다)
 *  - 헤더 '[↓ 설치]' 는 https://modudot.com/install 로 가는 일반 링크라서, 설치 팝업·플랫폼 감지는
 *    모두닷 설치 안내 페이지(/install)에서 처리합니다. (서브도메인마다 앱이 따로 깔리지 않게 통일)
 *  - ./sw.js 를 등록해 오프라인에서도 열리고, 새 배포는 자동으로 받아옵니다.
 */
(function () {
  "use strict";

  /* ---------- 헤더 내비게이션: 전체 도구 ▾ · 모바일 ≡ 시트 ---------- */
  function initNav() {
    var tools = document.querySelector("details.nav-tools");
    var more = document.querySelector("details.nav-more");
    var mobileBtn = document.getElementById("navMobileToggle");
    if (!tools && !more) return;

    function syncMobile() {
      if (mobileBtn && more) mobileBtn.setAttribute("aria-expanded", more.open ? "true" : "false");
    }

    if (mobileBtn && more) {
      mobileBtn.addEventListener("click", function (e) {
        e.preventDefault();
        e.stopPropagation();
        more.open = !more.open;
        syncMobile();
      });
    }

    [tools, more].forEach(function (d) {
      if (!d) return;
      d.addEventListener("toggle", function () {
        if (d.open) {
          [tools, more].forEach(function (other) {
            if (other && other !== d && other.open) other.open = false;
          });
        }
        syncMobile();
      });
    });

    document.addEventListener("click", function (e) {
      var t = e.target;
      if (mobileBtn && t && mobileBtn.contains && mobileBtn.contains(t)) return;
      [tools, more].forEach(function (d) {
        if (d && d.open && !(t && d.contains && d.contains(t))) d.open = false;
      });
      syncMobile();
    });

    document.addEventListener("keydown", function (e) {
      if (e.key !== "Escape") return;
      var opened = [tools, more].filter(function (d) { return d && d.open; });
      if (!opened.length) return;
      opened.forEach(function (d) { d.open = false; });
      syncMobile();
      var d0 = opened[0];
      if (d0 === more && mobileBtn && mobileBtn.offsetParent !== null) {
        mobileBtn.focus();
        return;
      }
      var s = d0.querySelector ? d0.querySelector("summary") : null;
      if (s && s.offsetParent !== null) s.focus();
    });

    if (more) {
      more.addEventListener("click", function (e) {
        var t = e.target;
        if (t && t.tagName === "A") { more.open = false; syncMobile(); }
      });
    }
  }

  /* ---------- 서비스 워커 등록 (오프라인 캐시) ---------- */
  if ("serviceWorker" in navigator && /^https?:$/.test(location.protocol)) {
    window.addEventListener("load", function () {
      navigator.serviceWorker.register("./sw.js", { updateViaCache: "none" }).catch(function () {});
    });
  }

  initNav();

  /* ---------- 3) 쿠키·맞춤형 광고 안내 — 첫 방문 1회, 화면 아래 슬림 고지 ----------
   * 닫으면 다시 표시하지 않으며 화면을 가로막지 않습니다. 문구·톤은 루트(modudot.com)와 동일. */
  (function () {
    var KEY = "modudot_cookie_notice_v1";
    var acked = false;
    try { acked = window.localStorage.getItem(KEY) === "1"; } catch (err) {}
    if (acked || document.getElementById("cookieNotice")) return;
    if (!document.body) return;
    var bar = document.createElement("aside");
    bar.id = "cookieNotice";
    bar.className = "ck-note";
    bar.setAttribute("role", "note");
    bar.setAttribute("aria-label", "쿠키 및 맞춤형 광고 안내");
    var text = document.createElement("p");
    text.className = "ck-text";
    text.appendChild(document.createTextNode("모두닷은 사이트 운영·광고 측정을 위해 Google 애드센스 쿠키를 사용할 수 있습니다. 맞춤형 광고는 "));
    var adsLink = document.createElement("a");
    adsLink.href = "https://adssettings.google.com/";
    adsLink.target = "_blank";
    adsLink.rel = "noopener noreferrer";
    adsLink.textContent = "Google 광고 설정";
    text.appendChild(adsLink);
    text.appendChild(document.createTextNode("에서 끌 수 있고, 자세한 내용은 "));
    var privacyLink = document.createElement("a");
    privacyLink.href = "/privacy#cookies";
    privacyLink.textContent = "개인정보 처리방침";
    text.appendChild(privacyLink);
    text.appendChild(document.createTextNode("에 있습니다."));
    var okBtn = document.createElement("button");
    okBtn.type = "button";
    okBtn.className = "ck-ok";
    okBtn.id = "cookieNoticeOk";
    okBtn.textContent = "확인";
    bar.appendChild(text);
    bar.appendChild(okBtn);
    document.body.appendChild(bar);
    okBtn.addEventListener("click", function () {
      try { window.localStorage.setItem(KEY, "1"); } catch (err) {}
      if (bar.parentNode) bar.parentNode.removeChild(bar);
    });
  })();

})();
