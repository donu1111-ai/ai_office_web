/* AI 비서실 — 복사 · 문서(.md) · PDF/인쇄 내보내기 공용 모듈
 *
 * 피클 미니앱(mini-apps/ai-office)과 GitHub Pages 웹(repos/ai_office_web)이
 * 같은 파일을 그대로 씁니다. 스타일까지 스스로 넣기 때문에 두 곳의 CSS는 건드리지 않습니다.
 *
 *   OfficeExport.messageBar({ entry, title, subtitle })  → 답변 하나용 [📋 복사][📄 .md][🖨️ PDF]
 *   OfficeExport.panelBar({ title, subtitle, slug, getEntries }) → 화면 전체용 [📋 전체 복사][📄 .md][🖨️ PDF]
 *   OfficeExport.toast(message, kind)
 *
 * entry = { who, role: 'pickle'|'muse'|'me', time, question, text, badge }
 */
(function () {
  'use strict';

  if (window.OfficeExport) return;

  var WEEK = ['일', '월', '화', '수', '목', '금', '토'];
  var APP_NAME = 'AI 비서실';
  var APP_SLUG = 'AI비서실';
  var STYLE_ID = 'oe-style';
  var DOC_STYLE_ID = 'oe-doc-style';

  /* ── 스타일 ──────────────────────────────────────────────
     두 앱의 색 변수에 기대지 않고 중립 색만 씁니다(라이트/다크 모두에서 읽히게). */
  var CSS = [
    '.oe-bar{display:flex;flex-wrap:wrap;align-items:center;gap:5px;min-width:0}',
    '.oe-btn{font-family:inherit;font-size:10.5px;font-weight:700;line-height:1;color:inherit;',
    'opacity:.62;background:transparent;border:1px solid rgba(128,132,140,.45);border-radius:999px;',
    'padding:5px 8px;min-height:26px;cursor:pointer;-webkit-tap-highlight-color:transparent;',
    'transition:opacity .15s ease,background .15s ease,transform .1s ease}',
    '.oe-btn:hover{opacity:1;background:rgba(128,132,140,.13)}',
    '.oe-btn:active{transform:translateY(1px)}',
    '.oe-btn:disabled{opacity:.35;cursor:default}',
    '.oe-msg-bar{margin-top:1px}',
    '.oe-msg-bar.is-end{align-self:flex-end}',
    '.oe-panel-bar{flex:0 0 auto;display:flex;align-items:center;justify-content:space-between;',
    'gap:8px;min-width:0;padding:6px 12px;background:inherit;border-bottom:1px solid rgba(128,132,140,.24)}',
    '.oe-panel-label{font-size:10.5px;font-weight:800;letter-spacing:.02em;opacity:.62;white-space:nowrap;',
    'font-family:inherit}',
    '.oe-panel-label b{font-weight:800;opacity:.95}',
    '.oe-toast{position:fixed;left:50%;bottom:calc(88px + env(safe-area-inset-bottom));z-index:80;',
    'transform:translate(-50%,10px);max-width:calc(100vw - 40px);padding:9px 16px;border-radius:999px;',
    'font-size:12.5px;font-weight:700;line-height:1.4;text-align:center;color:#fff;background:rgba(28,28,32,.93);',
    'box-shadow:0 10px 28px rgba(0,0,0,.3);opacity:0;pointer-events:none;',
    'transition:opacity .18s ease,transform .18s ease}',
    '.oe-toast.is-show{opacity:1;transform:translate(-50%,0)}',
    '.oe-toast.is-error{background:rgba(150,38,32,.96)}',
    '.oe-print{position:fixed;inset:0;z-index:70;display:flex;flex-direction:column;background:#e7e9ee;',
    'color:#17181c;font-family:-apple-system,BlinkMacSystemFont,"Pretendard","Apple SD Gothic Neo","Malgun Gothic",system-ui,sans-serif}',
    '.oe-print[hidden]{display:none!important}',
    '.oe-print-bar{flex:0 0 auto;display:flex;align-items:center;gap:6px;flex-wrap:wrap;',
    'padding:calc(8px + env(safe-area-inset-top)) 10px 8px;background:#fffdf8;border-bottom:1px solid #d9dce3}',
    '.oe-print-title{margin-right:auto;flex:0 0 auto;white-space:nowrap;font-size:12px;font-weight:800;letter-spacing:-.01em;color:#3d424b}',
    '.oe-print-bar .oe-btn{opacity:.9;color:#2a2e35;border-color:rgba(60,66,76,.32);font-size:11px;min-height:30px;padding:6px 11px}',
    '.oe-print-bar .oe-btn.is-primary{background:#17181c;border-color:#17181c;color:#fff;opacity:1}',
    '.oe-print-scroll{flex:1 1 auto;overflow:auto;-webkit-overflow-scrolling:touch;padding:14px 12px calc(26px + env(safe-area-inset-bottom))}',
    '.oe-print-hint{flex:1 1 100%;margin:2px 0 0;font-size:10.5px;line-height:1.5;color:#7b818b}',
    '.oe-page{width:100%;max-width:760px;margin:0 auto;background:#fff;color:#111;',
    'border-radius:10px;box-shadow:0 2px 8px rgba(0,0,0,.08),0 18px 44px -26px rgba(0,0,0,.35);',
    'padding:30px 26px 34px}',
    '.oe-page-kicker{margin:0 0 7px;font-size:9px;font-weight:800;letter-spacing:.22em;text-transform:uppercase;color:#8a8f99}',
    '.oe-page-title{margin:0;font-size:19px;font-weight:800;letter-spacing:-.02em;line-height:1.32;color:#111}',
    '.oe-page-meta{margin:7px 0 0;font-size:11px;color:#6b7079}',
    '.oe-page-rule{height:2px;margin:14px 0 18px;background:#17181c;border:0}',
    '.oe-item{margin:0 0 18px;padding:0 0 16px;border-bottom:1px solid #e6e8ec;',
    'break-inside:avoid;page-break-inside:avoid}',
    '.oe-item:last-child{margin-bottom:0;padding-bottom:0;border-bottom:0}',
    '.oe-item-head{display:flex;align-items:center;gap:7px;flex-wrap:wrap;margin-bottom:7px}',
    '.oe-item-who{font-size:10.5px;font-weight:800;padding:2px 8px;border-radius:999px;',
    'border:1px solid #d6d9df;background:#f4f5f7;color:#333}',
    '.oe-item-who.is-pickle{background:#eefaf3;border-color:#c8e9d9;color:#1d7a58}',
    '.oe-item-who.is-muse{background:#f2edfd;border-color:#dbd0f7;color:#5e42b0}',
    '.oe-item-who.is-gemini{background:#e9f4ff;border-color:#c2def7;color:#1f6fb2}',
    '.oe-item-who.is-me{background:#fff9d6;border-color:#f0e3a0;color:#6a5b12}',
    '.oe-item-badge{font-size:9.5px;font-weight:700;color:#6b7079;border:1px solid #e0e2e7;border-radius:999px;padding:1px 7px}',
    '.oe-item-time{margin-left:auto;font-size:10px;color:#8a8f99}',
    '.oe-item-q{margin:0 0 8px;padding:8px 10px;font-size:10.5pt;line-height:1.6;color:#3d424b;',
    'background:#f7f8fa;border-left:3px solid #c9cdd4;border-radius:0 6px 6px 0;',
    'white-space:pre-wrap;word-break:break-word}',
    '.oe-item-q b{display:block;margin-bottom:3px;font-size:8.5px;font-weight:800;letter-spacing:.16em;color:#8a8f99}',
    '.oe-item-body{margin:0;font-size:10.5pt;line-height:1.68;color:#111;white-space:pre-wrap;word-break:break-word}',
    '.oe-empty{margin:0;padding:18px 0;font-size:11pt;color:#8a8f99}',
    'body.oe-lock{overflow:hidden!important}',
    '.oe-sheet{position:fixed;inset:0;z-index:85;display:flex;align-items:flex-end;justify-content:center;background:rgba(15,16,20,.5)}',
    '.oe-sheet-card{width:100%;max-width:480px;max-height:84dvh;display:flex;flex-direction:column;gap:9px;',
    'background:#fffdf8;color:#1e2027;border-radius:18px 18px 0 0;padding:16px 14px calc(14px + env(safe-area-inset-bottom));',
    'box-shadow:0 -12px 40px rgba(0,0,0,.3);font-family:inherit}',
    '.oe-sheet-title{margin:0;font-size:14px;font-weight:800;letter-spacing:-.01em}',
    '.oe-sheet-hint{margin:0;font-size:11.5px;line-height:1.5;color:#6b7079}',
    '.oe-sheet-text{flex:1 1 auto;width:100%;min-height:132px;max-height:46dvh;resize:none;',
    'font-family:inherit;font-size:12.5px;line-height:1.6;color:#1e2027;background:#f5f6f8;',
    'border:1px solid #d9dce3;border-radius:10px;padding:10px;-webkit-user-select:text;user-select:text}',
    '.oe-sheet-actions{display:flex;justify-content:flex-end;gap:8px}',
    '.oe-sheet-btn{font-family:inherit;font-size:12.5px;font-weight:800;color:#2a2e35;background:#fff;',
    'border:1px solid #d0d4dc;border-radius:999px;padding:9px 15px;min-height:38px;cursor:pointer}',
    '.oe-sheet-btn.is-primary{background:#17181c;border-color:#17181c;color:#fff}',
    '@media (prefers-color-scheme:dark){',
    '.oe-sheet-card{background:#1d1f25;color:#f2efe6}',
    '.oe-sheet-text{background:#23262d;color:#f2efe6;border-color:#3b3f49}',
    '.oe-sheet-btn{background:#23262d;color:#f2efe6;border-color:#3b3f49}',
    '.oe-sheet-btn.is-primary{background:#f2efe6;border-color:#f2efe6;color:#1d1f25}',
    '.oe-sheet-hint{color:#8b877b}',
    '}',
    '@media print{',
    'html,body{height:auto!important;min-height:0!important;overflow:visible!important;background:#fff!important}',
    'body>*:not(.oe-print){display:none!important}',
    '.oe-print{position:static!important;inset:auto!important;display:block!important;background:#fff!important;color:#000!important}',
    '.oe-print-bar,.oe-toast,.oe-sheet{display:none!important}',
    '.oe-print-scroll{display:block!important;overflow:visible!important;padding:0!important}',
    '.oe-page{max-width:none!important;width:auto!important;margin:0!important;padding:0!important;',
    'border:0!important;border-radius:0!important;box-shadow:none!important;background:#fff!important;color:#000!important}',
    '.oe-page-rule{background:#000!important}',
    '.oe-item{border-bottom:1px solid #d0d3d9!important}',
    '.oe-item-who{background:#fff!important;border-color:#b9bcc3!important;color:#000!important}',
    '.oe-item-q{background:#fff!important;border-left:3px solid #9aa0a8!important;border-radius:0!important}',
    '.oe-item-body,.oe-item-q,.oe-item-time,.oe-item-badge,.oe-page-meta,.oe-page-title,.oe-page-kicker{color:#000!important}',
    '@page{size:A4;margin:16mm 14mm}',
    '}'
  ].join('');

  /* 내려받는 '인쇄용 HTML' 파일 안에서 쓰는 스타일 — 화면에서도 종이처럼 보이게. */
  var DOC_CSS = [
    'html,body{margin:0;padding:0;background:#eef0f3}',
    'body{font-family:-apple-system,BlinkMacSystemFont,"Pretendard","Apple SD Gothic Neo","Malgun Gothic",system-ui,sans-serif;',
    '-webkit-font-smoothing:antialiased}',
    '.oe-doc-wrap{padding:18px 14px 28px}',
    '.oe-print-bar{position:sticky;top:0;z-index:5;display:flex;justify-content:flex-end;gap:6px;',
    'padding:10px 14px;background:#fffdf8;border-bottom:1px solid #d9dce3}',
    '.oe-doc-btn{font-family:inherit;font-size:12px;font-weight:700;color:#fff;background:#17181c;border:1px solid #17181c;',
    'border-radius:999px;padding:8px 14px;cursor:pointer}',
    '.oe-page{width:100%;max-width:760px;margin:0 auto;background:#fff;color:#111;border-radius:10px;',
    'box-shadow:0 2px 8px rgba(0,0,0,.08);padding:30px 26px 34px}',
    '.oe-page-kicker{margin:0 0 7px;font-size:9px;font-weight:800;letter-spacing:.22em;text-transform:uppercase;color:#8a8f99}',
    '.oe-page-title{margin:0;font-size:19px;font-weight:800;letter-spacing:-.02em;line-height:1.32}',
    '.oe-page-meta{margin:7px 0 0;font-size:11px;color:#6b7079}',
    '.oe-page-rule{height:2px;margin:14px 0 18px;background:#17181c;border:0}',
    '.oe-item{margin:0 0 18px;padding:0 0 16px;border-bottom:1px solid #e6e8ec;break-inside:avoid}',
    '.oe-item:last-child{margin-bottom:0;padding-bottom:0;border-bottom:0}',
    '.oe-item-head{display:flex;align-items:center;gap:7px;flex-wrap:wrap;margin-bottom:7px}',
    '.oe-item-who{font-size:10.5px;font-weight:800;padding:2px 8px;border-radius:999px;border:1px solid #d6d9df;background:#f4f5f7;color:#333}',
    '.oe-item-who.is-pickle{background:#eefaf3;border-color:#c8e9d9;color:#1d7a58}',
    '.oe-item-who.is-muse{background:#f2edfd;border-color:#dbd0f7;color:#5e42b0}',
    '.oe-item-who.is-gemini{background:#e9f4ff;border-color:#c2def7;color:#1f6fb2}',
    '.oe-item-who.is-me{background:#fff9d6;border-color:#f0e3a0;color:#6a5b12}',
    '.oe-item-badge{font-size:9.5px;font-weight:700;color:#6b7079;border:1px solid #e0e2e7;border-radius:999px;padding:1px 7px}',
    '.oe-item-time{margin-left:auto;font-size:10px;color:#8a8f99}',
    '.oe-item-q{margin:0 0 8px;padding:8px 10px;font-size:10.5pt;line-height:1.6;color:#3d424b;background:#f7f8fa;',
    'border-left:3px solid #c9cdd4;border-radius:0 6px 6px 0;white-space:pre-wrap;word-break:break-word}',
    '.oe-item-q b{display:block;margin-bottom:3px;font-size:8.5px;font-weight:800;letter-spacing:.16em;color:#8a8f99}',
    '.oe-item-body{margin:0;font-size:10.5pt;line-height:1.68;white-space:pre-wrap;word-break:break-word}',
    '.oe-empty{margin:0;padding:18px 0;font-size:11pt;color:#8a8f99}',
    '@media print{',
    'html,body{background:#fff}',
    '.oe-print-bar{display:none!important}',
    '.oe-doc-wrap{padding:0!important}',
    '.oe-page{max-width:none;margin:0;padding:0;border:0;border-radius:0;box-shadow:none}',
    '.oe-page-rule{background:#000}',
    '.oe-item{border-bottom:1px solid #d0d3d9}',
    '.oe-item-who{background:#fff;border-color:#b9bcc3;color:#000}',
    '.oe-item-q{background:#fff;border-left:3px solid #9aa0a8;border-radius:0}',
    '@page{size:A4;margin:16mm 14mm}',
    '}'
  ].join('');

  /* ── 작은 도우미 ───────────────────────────────────────── */
  function el(tag, cls, text) {
    var node = document.createElement(tag);
    if (cls) node.className = cls;
    if (text !== undefined && text !== null) node.textContent = text;
    return node;
  }

  function pad2(value) {
    return String(value).padStart(2, '0');
  }

  function ampm(date) {
    var hours = date.getHours();
    var suffix = hours < 12 ? '오전' : '오후';
    var display = hours % 12 === 0 ? 12 : hours % 12;
    return suffix + ' ' + display + ':' + pad2(date.getMinutes());
  }

  function longDate(date) {
    return date.getFullYear() + '년 ' + (date.getMonth() + 1) + '월 ' + date.getDate() +
      '일 (' + WEEK[date.getDay()] + ') ' + ampm(date);
  }

  function fileStamp(date) {
    return '' + date.getFullYear() + pad2(date.getMonth() + 1) + pad2(date.getDate()) +
      '-' + pad2(date.getHours()) + pad2(date.getMinutes());
  }

  function safeName(text) {
    return String(text || '').replace(/[\\/:*?"<>|\r\n\t]/g, ' ').replace(/\s+/g, ' ').trim();
  }

  function escapeHtml(text) {
    return String(text === undefined || text === null ? '' : text)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function ensureStyle() {
    if (document.getElementById(STYLE_ID)) return;
    var style = document.createElement('style');
    style.id = STYLE_ID;
    style.textContent = CSS;
    (document.head || document.documentElement).appendChild(style);
  }

  /* ── 토스트 ────────────────────────────────────────────── */
  var toastTimer = null;

  function toast(message, kind) {
    if (!message) return;
    ensureStyle();
    var node = document.getElementById('oe-toast');
    if (!node) {
      node = el('div', 'oe-toast');
      node.id = 'oe-toast';
      node.setAttribute('role', 'status');
      node.setAttribute('aria-live', 'polite');
      document.body.appendChild(node);
    }
    node.textContent = message;
    node.classList.toggle('is-error', kind === 'error');
    node.classList.remove('is-show');
    void node.offsetWidth;
    node.classList.add('is-show');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(function () { node.classList.remove('is-show'); }, 2400);
  }

  /* ── 클립보드 ────────────────────────────────────────────
     1) 동기 execCommand — 사용자가 누른 탭 안에서 바로 실행되어야 성공률이 높다
     2) navigator.clipboard — https 웹 브라우저에서 확실
     3) 둘 다 막히면(앱 WebView) 선택 시트로 원문을 보여 준다 */
  function legacyCopy(text) {
    var scrollX = window.pageXOffset || 0;
    var scrollY = window.pageYOffset || 0;
    var area = null;
    try {
      area = document.createElement('textarea');
      area.value = text;
      area.setAttribute('readonly', 'readonly');
      // 화면 밖으로 밀지 않고(포커스로 스크롤이 튀는 것 방지) 투명하게 덮어 둔다.
      area.style.position = 'fixed';
      area.style.top = '0';
      area.style.left = '0';
      area.style.width = '1px';
      area.style.height = '1px';
      area.style.padding = '0';
      area.style.border = '0';
      area.style.opacity = '0';
      area.style.zIndex = '-1';
      document.body.appendChild(area);
      try { area.focus({ preventScroll: true }); } catch (error) { area.focus(); }
      area.select();
      try { area.setSelectionRange(0, area.value.length); } catch (error) { /* 무시 */ }
      var ok = false;
      try { ok = document.execCommand('copy'); } catch (error) { ok = false; }
      return !!ok;
    } catch (error) {
      return false;
    } finally {
      if (area && area.parentNode) {
        try { area.parentNode.removeChild(area); } catch (error) { /* 무시 */ }
      }
      if (window.pageXOffset !== scrollX || window.pageYOffset !== scrollY) {
        try { window.scrollTo(scrollX, scrollY); } catch (error) { /* 무시 */ }
      }
    }
  }

  function copyText(text) {
    var value = String(text === undefined || text === null ? '' : text);
    return new Promise(function (resolve) {
      if (legacyCopy(value)) {
        resolve(true);
        return;
      }
      if (navigator.clipboard && navigator.clipboard.writeText) {
        navigator.clipboard.writeText(value).then(function () {
          resolve(true);
        }, function () {
          resolve(false);
        });
        return;
      }
      resolve(false);
    });
  }

  /* ── 복사가 막힌 화면(앱 WebView 등)을 위한 선택 시트 ───── */
  var sheetEl = null;

  function closeCopySheet() {
    if (!sheetEl) return;
    try { document.body.removeChild(sheetEl); } catch (error) { /* 무시 */ }
    sheetEl = null;
    if (!overlayEl) document.body.classList.remove('oe-lock');
  }

  function openCopySheet(text, label) {
    ensureStyle();
    closeCopySheet();
    var overlay = el('div', 'oe-sheet');
    var card = el('div', 'oe-sheet-card');
    card.setAttribute('role', 'dialog');
    card.setAttribute('aria-modal', 'true');
    card.appendChild(el('h2', 'oe-sheet-title', label || '복사할 내용'));
    card.appendChild(el('p', 'oe-sheet-hint', '자동 복사가 막혀 있어요. [전체 선택]을 누른 뒤 내용을 길게 눌러 [복사]를 선택해 주세요.'));

    var area = document.createElement('textarea');
    area.className = 'oe-sheet-text';
    area.readOnly = true;
    area.spellcheck = false;
    area.value = text;
    card.appendChild(area);

    var actions = el('div', 'oe-sheet-actions');
    function selectAll() {
      try {
        area.focus();
        area.select();
        area.setSelectionRange(0, area.value.length);
      } catch (error) { /* 무시 */ }
      // 선택 후 브라우저가 끝으로 스크롤하므로, 첫 줄이 보이게 되돌린다.
      setTimeout(function () { try { area.scrollTop = 0; } catch (error) { /* 무시 */ } }, 40);
    }

    var selectButton = el('button', 'oe-sheet-btn', '전체 선택');
    selectButton.type = 'button';
    selectButton.addEventListener('click', selectAll);
    var closeButton = el('button', 'oe-sheet-btn is-primary', '닫기');
    closeButton.type = 'button';
    closeButton.addEventListener('click', closeCopySheet);
    actions.appendChild(selectButton);
    actions.appendChild(closeButton);
    card.appendChild(actions);

    overlay.appendChild(card);
    overlay.addEventListener('click', function (event) { if (event.target === overlay) closeCopySheet(); });
    document.body.appendChild(overlay);
    document.body.classList.add('oe-lock');
    sheetEl = overlay;
    setTimeout(selectAll, 80);
  }

  function copyOrSheet(text, label, okMessage) {
    copyText(text).then(function (ok) {
      if (ok) { toast(okMessage || '복사됐습니다'); return; }
      openCopySheet(text, label);
    });
  }

  /* ── 파일 저장 (아이폰에서는 공유 시트가 열립니다) ───────── */
  function saveText(filename, text, mime) {
    try {
      var blob = new Blob([text], { type: (mime || 'text/plain') + ';charset=utf-8' });
      var url = URL.createObjectURL(blob);
      var link = document.createElement('a');
      link.href = url;
      link.download = safeName(filename) || 'AI비서실.txt';
      link.rel = 'noopener';
      link.style.display = 'none';
      document.body.appendChild(link);
      link.click();
      setTimeout(function () {
        try { document.body.removeChild(link); } catch (error) { /* 무시 */ }
        try { URL.revokeObjectURL(url); } catch (error) { /* 무시 */ }
      }, 5000);
      return true;
    } catch (error) {
      return false;
    }
  }

  /* ── 마크다운 ──────────────────────────────────────────── */
  function entryMarkdown(entry, number) {
    var lines = [];
    var heading = (number ? number + '. ' : '') + entry.who;
    if (entry.badge) heading += ' · ' + entry.badge;
    if (entry.time) heading += ' · ' + entry.time;
    lines.push('### ' + heading, '');
    if (entry.question) {
      lines.push('**지시**', '', '> ' + String(entry.question).replace(/\r?\n/g, '\n> '), '');
      lines.push('**답변**', '', String(entry.text || ''), '');
    } else {
      lines.push(String(entry.text || ''), '');
    }
    return lines.join('\n');
  }

  function buildMarkdown(meta) {
    var entries = meta.entries || [];
    var lines = ['# ' + meta.title, ''];
    if (meta.subtitle) lines.push('_' + meta.subtitle + '_', '');
    lines.push('---', '');
    if (!entries.length) {
      lines.push('(내보낼 내용이 없어요.)', '');
    } else {
      entries.forEach(function (entry, index) {
        lines.push(entryMarkdown(entry, entries.length > 1 ? index + 1 : 0));
      });
    }
    lines.push('---', '', 'AI 비서실 · 피클 + 메타 뮤즈 + 제미나이');
    return lines.join('\n').replace(/\n{4,}/g, '\n\n\n').trim() + '\n';
  }

  /* ── 인쇄/PDF 문서 ─────────────────────────────────────── */
  function buildPage(meta) {
    var page = el('article', 'oe-page');
    page.appendChild(el('p', 'oe-page-kicker', meta.kicker || APP_NAME));
    page.appendChild(el('h1', 'oe-page-title', meta.title));
    if (meta.subtitle) page.appendChild(el('p', 'oe-page-meta', meta.subtitle));
    page.appendChild(el('div', 'oe-page-rule'));

    var entries = meta.entries || [];
    if (!entries.length) {
      page.appendChild(el('p', 'oe-empty', '내보낼 내용이 없어요.'));
      return page;
    }
    entries.forEach(function (entry) {
      var item = el('section', 'oe-item');
      var head = el('div', 'oe-item-head');
      head.appendChild(el('span', 'oe-item-who is-' + (entry.role || 'muse'), entry.who));
      if (entry.badge) head.appendChild(el('span', 'oe-item-badge', entry.badge));
      if (entry.time) head.appendChild(el('span', 'oe-item-time', entry.time));
      item.appendChild(head);

      if (entry.question) {
        var question = el('div', 'oe-item-q');
        question.appendChild(el('b', null, '지시'));
        question.appendChild(document.createTextNode(String(entry.question)));
        item.appendChild(question);
      }
      item.appendChild(el('div', 'oe-item-body', String(entry.text || '')));
      page.appendChild(item);
    });
    return page;
  }

  function printableHtml(meta) {
    var page = buildPage(meta);
    return '<!doctype html>\n<html lang="ko">\n<head>\n<meta charset="utf-8">\n' +
      '<meta name="viewport" content="width=device-width, initial-scale=1">\n' +
      '<title>' + escapeHtml(meta.title) + '</title>\n<style>' + DOC_CSS + '</style>\n</head>\n<body>\n' +
      '<div class="oe-print-bar"><button type="button" class="oe-doc-btn" onclick="window.print()">🖨️ 인쇄 / PDF 저장</button></div>\n' +
      '<div class="oe-doc-wrap">' + page.outerHTML + '</div>\n</body>\n</html>\n';
  }

  var overlayEl = null;

  function closeDocument() {
    if (!overlayEl) return;
    try { document.body.removeChild(overlayEl); } catch (error) { /* 무시 */ }
    overlayEl = null;
    document.body.classList.remove('oe-lock');
  }

  function openDocument(meta) {
    ensureStyle();
    closeDocument();

    var overlay = el('div', 'oe-print');
    var bar = el('div', 'oe-print-bar');
    bar.appendChild(el('span', 'oe-print-title', '인쇄 · PDF'));

    var printButton = el('button', 'oe-btn is-primary', '🖨️ 인쇄 / PDF');
    printButton.type = 'button';
    printButton.addEventListener('click', function () {
      try { window.print(); } catch (error) { toast('인쇄 창을 열지 못했어요. 인쇄용 HTML로 저장해 보세요.', 'error'); }
    });

    var htmlButton = el('button', 'oe-btn', '⬇︎ 인쇄용 HTML');
    htmlButton.type = 'button';
    htmlButton.addEventListener('click', function () {
      var name = (meta.slug || APP_SLUG) + '-' + fileStamp(new Date()) + '.html';
      if (saveText(name, printableHtml(meta), 'text/html')) toast('인쇄용 HTML을 저장했어요');
      else toast('파일을 만들지 못했어요', 'error');
    });

    var closeButton = el('button', 'oe-btn', '닫기');
    closeButton.type = 'button';
    closeButton.addEventListener('click', closeDocument);

    bar.appendChild(printButton);
    bar.appendChild(htmlButton);
    bar.appendChild(closeButton);
    bar.appendChild(el('p', 'oe-print-hint', '인쇄 창이 안 뜨면 ‘인쇄용 HTML’로 저장해 브라우저에서 열고 인쇄하세요.'));

    var scroll = el('div', 'oe-print-scroll');
    scroll.appendChild(buildPage(meta));

    overlay.appendChild(bar);
    overlay.appendChild(scroll);
    document.body.appendChild(overlay);
    document.body.classList.add('oe-lock');
    overlayEl = overlay;
    scroll.scrollTop = 0;
  }

  var escBound = false;
  function bindEscape() {
    if (escBound) return;
    escBound = true;
    document.addEventListener('keydown', function (event) {
      if (event.key !== 'Escape') return;
      if (sheetEl) { closeCopySheet(); return; }
      if (overlayEl) closeDocument();
    });
  }

  /* ── 버튼 묶음 ─────────────────────────────────────────── */
  function makeButton(label, aria) {
    var button = el('button', 'oe-btn', label);
    button.type = 'button';
    if (aria) {
      button.setAttribute('aria-label', aria);
      button.title = aria;
    }
    return button;
  }

  function docMeta(opts) {
    var now = new Date();
    var entries = opts.entries || [];
    return {
      kicker: opts.kicker || APP_NAME,
      title: opts.title,
      subtitle: opts.subtitle || (entries.length + '건 · ' + longDate(now) + ' 내보냄'),
      slug: opts.slug || APP_SLUG,
      entries: entries
    };
  }

  /* 답변 하나에 붙는 [📋 복사][📄 .md][🖨️ PDF] */
  function messageBar(opts) {
    ensureStyle();
    bindEscape();
    var entry = opts.entry || {};
    var endsAligned = !!opts.end;
    var bar = el('div', 'oe-bar oe-msg-bar' + (endsAligned ? ' is-end' : ''));
    var title = opts.title || (entry.who ? entry.who + ' 답변' : APP_NAME);
    var slug = opts.slug || safeName(APP_SLUG + '-' + (entry.who || '답변'));

    var copyButton = makeButton('📋 복사', '이 답변 전체를 복사');
    copyButton.addEventListener('click', function () {
      copyOrSheet(entry.text || '', '복사할 답변');
    });

    var mdButton = makeButton('📄 .md', '이 답변을 마크다운 파일로 저장');
    mdButton.addEventListener('click', function () {
      var meta = docMeta({
        title: title,
        subtitle: longDate(new Date()) + ' 내보냄',
        slug: slug,
        entries: [entry]
      });
      var name = safeName(slug) + '-' + fileStamp(new Date()) + '.md';
      if (saveText(name, buildMarkdown(meta), 'text/markdown')) toast('.md 파일을 저장했어요');
      else toast('파일을 만들지 못했어요', 'error');
    });

    var pdfButton = makeButton('🖨️ PDF', '이 답변을 인쇄하거나 PDF로 저장');
    pdfButton.addEventListener('click', function () {
      openDocument(docMeta({
        title: title,
        subtitle: longDate(new Date()) + ' 내보냄',
        slug: slug,
        entries: [entry]
      }));
    });

    bar.appendChild(copyButton);
    bar.appendChild(mdButton);
    bar.appendChild(pdfButton);
    return bar;
  }

  /* 화면 전체에 붙는 [📋 전체 복사][📄 .md][🖨️ PDF] */
  function panelBar(opts) {
    ensureStyle();
    bindEscape();
    var wrap = el('div', 'oe-panel-bar');
    wrap.hidden = true;

    var label = el('span', 'oe-panel-label');
    var labelText = document.createTextNode('내보내기');
    label.appendChild(labelText);
    var count = el('b');
    label.appendChild(document.createTextNode(' '));
    label.appendChild(count);

    var bar = el('div', 'oe-bar');
    var title = opts.title || APP_NAME;

    function entriesNow() {
      try {
        var list = opts.getEntries ? opts.getEntries() : [];
        return Array.isArray(list) ? list.filter(function (entry) {
          return entry && (entry.text || entry.question);
        }) : [];
      } catch (error) {
        return [];
      }
    }

    function meta() {
      return docMeta({
        title: title,
        kicker: APP_NAME,
        slug: opts.slug || safeName(APP_SLUG + '-' + title),
        entries: entriesNow()
      });
    }

    var copyButton = makeButton('📋 전체 복사', title + ' 전체를 마크다운으로 복사');
    copyButton.addEventListener('click', function () {
      var list = entriesNow();
      if (!list.length) { toast('내보낼 내용이 없어요', 'error'); return; }
      copyOrSheet(buildMarkdown(meta()), '전체 복사 (' + list.length + '건)',
        '전체 ' + list.length + '건을 복사했어요');
    });

    var mdButton = makeButton('📄 .md', title + ' 전체를 마크다운 파일로 저장');
    mdButton.addEventListener('click', function () {
      var list = entriesNow();
      if (!list.length) { toast('내보낼 내용이 없어요', 'error'); return; }
      var slug = opts.slug || safeName(APP_SLUG + '-' + title);
      var name = safeName(slug) + '-' + fileStamp(new Date()) + '.md';
      if (saveText(name, buildMarkdown(meta()), 'text/markdown')) toast('.md 파일을 저장했어요 (' + list.length + '건)');
      else toast('파일을 만들지 못했어요', 'error');
    });

    var pdfButton = makeButton('🖨️ PDF', title + ' 전체를 인쇄하거나 PDF로 저장');
    pdfButton.addEventListener('click', function () {
      if (!entriesNow().length) { toast('내보낼 내용이 없어요', 'error'); return; }
      openDocument(meta());
    });

    bar.appendChild(copyButton);
    bar.appendChild(mdButton);
    bar.appendChild(pdfButton);
    wrap.appendChild(label);
    wrap.appendChild(bar);

    function refresh() {
      var list = entriesNow();
      wrap.hidden = list.length === 0;
      count.textContent = list.length + '건';
    }

    refresh();
    return { el: wrap, refresh: refresh };
  }

  window.OfficeExport = {
    version: '1.0',
    copy: copyText,
    save: saveText,
    toast: toast,
    markdown: buildMarkdown,
    messageBar: messageBar,
    panelBar: panelBar,
    openDocument: openDocument,
    closeDocument: closeDocument
  };
})();
