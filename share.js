/* 모두닷 엑셀·CSV 변환기 — 결과 공유 (공통 모듈)
 *
 *  - 결과 화면의 [data-share-tool] 버튼 하나로 "이 페이지 링크 + 한 줄 요약"을 공유합니다.
 *    · 모바일(navigator.share 지원): 기기 기본 공유 시트(제목 + 요약 + 주소)
 *    · 데스크톱(navigator.share 미지원): 클립보드에 복사 + 짧은 안내 토스트
 *  - 공유 문구에는 건수만 넣습니다. 카드 명세서의 가맹점·이용금액·날짜·파일 이름 등
 *    입력 내용은 읽지 않으며, 어떤 서버로도 보내지 않습니다.
 *  - DOM API(createElement·textContent)만 사용합니다. HTML 문자열 주입·eval·외부 요청 없음.
 */
(function () {
  'use strict';

  function $(id) { return document.getElementById(id); }

  function textOf(id) {
    var el = $(id);
    return el ? String(el.textContent || '').trim() : '';
  }

  function countOf(id) {
    var m = /^([\d,]+)\s*건/.exec(textOf(id));
    return m ? m[1].replace(/,/g, '') : null;
  }

  function resultOpen() {
    var r = $('result-area');
    return !!r && !r.hidden;
  }

  /* 도구별 공유 문구 — summary()는 화면의 건수만 읽습니다(금액·가맹점·내역 미사용). */
  var CONFIG = {
    'card-analyzer': {
      title: '카드 명세서 소비 해부기',
      desc: '카드 명세서에서 고정비·큰 지출·반복 결제를 브라우저에서 분류하는 무료 도구',
      ready: resultOpen,
      summary: function () {
        var m = /결제\s*([\d,]+)\s*건/.exec(textOf('stat-total-sub'));
        var total = m ? m[1].replace(/,/g, '') : null;
        var fixed = countOf('stat-fixed-sub');
        var repeat = countOf('stat-repeat-sub');
        if (total === null || fixed === null || repeat === null) return '';
        return '결제 ' + total + '건 분석 · 고정비 ' + fixed + '건 · 반복 결제 의심 ' + repeat + '건';
      }
    }
  };

  function pageUrl() {
    return location.origin + location.pathname;
  }

  function buildShare(key) {
    var cfg = CONFIG[key];
    var url = pageUrl();
    var summary = '';
    try { summary = String(cfg.summary() || ''); } catch (e) { summary = ''; }
    summary = summary.replace(/\s+/g, ' ').trim().slice(0, 140) || cfg.desc;
    return {
      title: cfg.title,
      text: '[' + cfg.title + '] ' + summary,
      url: url,
      clipboard: '[' + cfg.title + '] ' + summary + '\n' + url
    };
  }

  function isReady(key) {
    var cfg = CONFIG[key];
    if (!cfg) return false;
    try { return !!cfg.ready(); } catch (e) { return false; }
  }

  /* ---------- 클립보드 복사 ---------- */
  function legacyCopy(text) {
    var ta = document.createElement('textarea');
    ta.className = 'share-copy-proxy';
    ta.textContent = text;
    ta.setAttribute('readonly', '');
    ta.setAttribute('aria-hidden', 'true');
    ta.setAttribute('tabindex', '-1');
    document.body.appendChild(ta);
    var ok = false;
    try {
      ta.select();
      ok = !!document.execCommand('copy');
    } catch (e) { ok = false; }
    if (ta.parentNode) ta.parentNode.removeChild(ta);
    return ok;
  }

  function copyText(text) {
    if (navigator.clipboard && navigator.clipboard.writeText && window.isSecureContext) {
      return navigator.clipboard.writeText(text).then(
        function () { return true; },
        function () { return legacyCopy(text); }
      );
    }
    return Promise.resolve(legacyCopy(text));
  }

  /* ---------- 안내 토스트 ---------- */
  var toastEl = null;
  var toastTimer = null;

  function showToast(message) {
    if (!toastEl) {
      toastEl = document.createElement('div');
      toastEl.id = 'share-toast';
      toastEl.className = 'share-toast';
      toastEl.setAttribute('role', 'status');
      toastEl.setAttribute('aria-live', 'polite');
      document.body.appendChild(toastEl);
    }
    toastEl.textContent = message;
    toastEl.classList.add('is-show');
    if (toastTimer) clearTimeout(toastTimer);
    toastTimer = setTimeout(function () {
      toastEl.classList.remove('is-show');
    }, 2200);
  }

  function copyResult(data) {
    copyText(data.clipboard).then(function (ok) {
      if (ok) showToast('링크와 요약을 복사했어요');
      else showToast('자동 복사가 안 됐어요. 주소창의 링크를 직접 복사해 주세요.');
    });
  }

  function onShareClick(btn) {
    var key = btn.getAttribute('data-share-tool');
    if (!CONFIG[key]) return;
    if (!isReady(key)) {
      showToast('결과가 나오면 공유할 수 있어요.');
      return;
    }
    var data = buildShare(key);
    if (typeof navigator.share === 'function') {
      navigator.share({ title: data.title + ' — 모두닷', text: data.text, url: data.url })
        .catch(function (err) {
          if (err && err.name === 'AbortError') return; /* 사용자가 공유 시트를 닫음 */
          copyResult(data); /* 공유 시트를 못 열면 클립보드 복사로 대체 */
        });
    } else {
      copyResult(data);
    }
  }

  var buttons = [];
  function sync() {
    buttons.forEach(function (btn) {
      var hide = !isReady(btn.getAttribute('data-share-tool'));
      if (btn.hidden !== hide) btn.hidden = hide;
    });
  }

  function init() {
    buttons = Array.prototype.slice.call(document.querySelectorAll('[data-share-tool]'));
    buttons.forEach(function (btn) {
      btn.addEventListener('click', function () { onShareClick(btn); });
    });
    sync();
    if (typeof MutationObserver === 'function') {
      var mo = new MutationObserver(sync);
      mo.observe(document.body, {
        attributes: true, subtree: true,
        attributeFilter: ['hidden', 'data-share-summary']
      });
    }
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init);
  } else {
    init();
  }
})();
