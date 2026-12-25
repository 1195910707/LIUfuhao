'use strict';

(function () {
  if (window.__WM2W_CONTENT_LOADED__) return;
  window.__WM2W_CONTENT_LOADED__ = true;

  const FORMULA_SELECTOR = [
    '.katex-display',
    '.katex',
    '.katex-html',
    'mjx-container',
    '.MathJax_Display',
    '.MathJax',
    '.ztext-math',
    '.math-inline',
    '.math-block',
    '.math-display',
    '.mwe-math-element',
    '[data-tex]',
    '[data-latex]',
    '[data-math]',
    'math',
  ].join(',');

  const OUTER_FORMULA_SELECTOR = '.katex-display, .katex, .MathJax_Display, mjx-container, .mwe-math-element, .ztext-math, .math-block, .math-display';

  let reqCounter = 0;
  let wm2wConfig = { enabled: true, formatOverride: '' };

  if (typeof chrome !== 'undefined' && chrome.storage && chrome.storage.local) {
    chrome.storage.local.get({ enabled: true, formatOverride: '' }, (cfg) => {
      wm2wConfig = {
        enabled: cfg.enabled !== false,
        formatOverride: cfg.formatOverride || '',
      };
    });
    chrome.storage.onChanged.addListener((changes, areaName) => {
      if (areaName !== 'local') return;
      if (changes.enabled) wm2wConfig.enabled = changes.enabled.newValue !== false;
      if (changes.formatOverride) wm2wConfig.formatOverride = changes.formatOverride.newValue || '';
    });
  }

  function toElement(node) {
    if (!node) return null;
    if (node.nodeType === 3) return node.parentElement || null; // Text node
    if (node instanceof Element || (typeof node.closest === 'function')) return node;
    return node.parentElement || null;
  }

  function findFormulaRoot(evtOrNode) {
    const candidates = [];
    if (evtOrNode && typeof evtOrNode.composedPath === 'function') {
      const path = evtOrNode.composedPath();
      for (let i = 0; i < path.length; i += 1) {
        const el = toElement(path[i]);
        if (el) candidates.push(el);
      }
    } else {
      const el = toElement(evtOrNode && evtOrNode.target ? evtOrNode.target : evtOrNode);
      if (el) candidates.push(el);
    }

    for (let i = 0; i < candidates.length; i += 1) {
      const match = candidates[i].closest(FORMULA_SELECTOR);
      if (match) {
        const outer = match.closest(OUTER_FORMULA_SELECTOR);
        return outer || match;
      }
    }
    return null;
  }

  function queryPageMathJax(root) {
    reqCounter += 1;
    const reqId = String(reqCounter);
    root.setAttribute('data-wm2w-req', reqId);
    root.removeAttribute('data-wm2w-tex');
    window.dispatchEvent(new CustomEvent('webmath2word-query-tex', { detail: { reqId } }));
    const tex = root.getAttribute('data-wm2w-tex') || '';
    const display = root.getAttribute('data-wm2w-display') === '1';
    root.removeAttribute('data-wm2w-req');
    root.removeAttribute('data-wm2w-tex');
    root.removeAttribute('data-wm2w-display');
    return { tex: tex.trim(), display };
  }

  function extractFormulaData(root) {
    let tex = '';
    let mathml = '';
    let display = false;

    if (
      root.classList.contains('katex-display') ||
      root.classList.contains('MathJax_Display') ||
      root.classList.contains('math-block') ||
      root.classList.contains('math-display') ||
      (root.tagName && root.tagName.toLowerCase() === 'mjx-container' && root.getAttribute('display') === 'true')
    ) {
      display = true;
    }

    // 1. Direct attributes (Zhihu, Gemini, custom sites)
    const attrTex =
      root.getAttribute('data-tex') ||
      root.getAttribute('data-latex') ||
      root.getAttribute('data-math') ||
      root.getAttribute('alttext');
    if (attrTex && attrTex.trim()) {
      tex = attrTex.trim();
    }

    // 2. KaTeX / Wikipedia annotation
    if (!tex) {
      const ann =
        root.querySelector('annotation[encoding="application/x-tex"], annotation[encoding="application/x-latex"]') ||
        root.querySelector('annotation');
      if (ann && ann.textContent) {
        tex = ann.textContent.trim();
      }
    }

    // 3. MathJax v2 adjacent script[type^="math/tex"]
    if (!tex && root.nextElementSibling && root.nextElementSibling.matches('script[type^="math/tex"]')) {
      tex = (root.nextElementSibling.textContent || '').trim();
      if ((root.nextElementSibling.getAttribute('type') || '').includes('mode=display')) {
        display = true;
      }
    }

    // 4. MathJax runtime query via MAIN world page_bridge.js
    if (!tex) {
      const queried = queryPageMathJax(root);
      if (queried.tex) {
        tex = queried.tex;
        if (queried.display) display = true;
      }
    }

    // 5. Fallback MathML element
    const mmlEl = root.tagName && root.tagName.toLowerCase() === 'math' ? root : root.querySelector('math');
    if (mmlEl) {
      mathml = mmlEl.outerHTML;
      if (!tex && mmlEl.getAttribute('alttext')) {
        tex = mmlEl.getAttribute('alttext').trim();
      }
    }

    // 6. Wikipedia fallback <img alt="...">
    if (!tex && !mathml) {
      const img = root.querySelector('img[alt]');
      if (img && img.alt) {
        tex = img.alt.trim();
      }
    }

    return { tex: cleanLatexOffline(tex), mathml, display };
  }

  function cleanLatexOffline(raw) {
    let s = (raw || '').replace(/\u00a0/g, ' ').replace(/[\u200b\ufeff]/g, '').trim();
    if (!s) return '';
    // Unwrap outer delimiters
    const pairs = [['$$', '$$'], ['\\[', '\\]'], ['\\(', '\\)'], ['$', '$']];
    for (const [o, c] of pairs) {
      if (s.length > o.length + c.length && s.startsWith(o) && s.endsWith(c)) {
        s = s.slice(o.length, s.length - c.length).trim();
        break;
      }
    }
    s = s.replace(/^\\begin\{equation\*?\}([\s\S]*?)\\end\{equation\*?\}$/, '$1').trim();
    s = s.replace(/\\label\*?\{[^{}]*\}/g, '');
    s = s.replace(/\\(?:nonumber|notag)\b/g, '');
    s = s.replace(/\\tag\*?\{[^{}]*(?:\{[^{}]*\}[^{}]*)*\}/g, '');
    s = s.replace(/\\(?:l?eqno)\s+.*$/, '');
    s = s.replace(/(?:\\qquad|\\quad|\\hfill|\\hspace\*?\{[^{}]*\}|\\[,;: ]|~|&)\s*(?:\\(?:text|mathrm|mbox)\s*\{[^{}]*\d+[^{}]*\}|\(\s*\d+(?:\.\d+)*[a-zA-Z]?\s*\)|（\s*\d+(?:\.\d+)*[a-zA-Z]?\s*）)\s*$/, '');
    s = s.replace(/([.,;])\s*(?:\(\s*\d+(?:\.\d+)*[a-zA-Z]?\s*\)|（\s*\d+(?:\.\d+)*[a-zA-Z]?\s*）)\s*$/, '$1');
    const sp = /^(?:[\s\u00a0]+|\\qquad|\\quad|\\enspace|\\thinspace|\\medspace|\\thickspace|\\hfill|\\hspace\*?\{[^{}]*\}|\\[,;:! ]|~)+/;
    const spEnd = /(?:[\s\u00a0]+|\\qquad|\\quad|\\enspace|\\thinspace|\\medspace|\\thickspace|\\hfill|\\hspace\*?\{[^{}]*\}|\\[,;:! ]|~)+$/;
    let prev = null;
    while (prev !== s) {
      prev = s;
      s = s.replace(sp, '').replace(spEnd, '').trim();
    }
    return s;
  }

  function showToast(anchorEl, message, isError) {
    const toast = document.createElement('div');
    toast.className = 'wm2w-toast' + (isError ? ' wm2w-toast-err' : '');
    toast.textContent = message;
    document.body.appendChild(toast);

    const rect = anchorEl.getBoundingClientRect();
    const top = Math.max(12, rect.top - 38);
    const left = Math.min(window.innerWidth - 280, Math.max(12, rect.left));
    toast.style.top = `${top}px`;
    toast.style.left = `${left}px`;

    requestAnimationFrame(() => toast.classList.add('wm2w-toast-show'));
    setTimeout(() => {
      toast.classList.remove('wm2w-toast-show');
      setTimeout(() => toast.remove(), 220);
    }, 1500);
  }

  async function copyTextFallback(text) {
    try {
      await navigator.clipboard.writeText(text);
      return true;
    } catch (_e) {
      const ta = document.createElement('textarea');
      ta.value = text;
      ta.style.position = 'fixed';
      ta.style.opacity = '0';
      document.body.appendChild(ta);
      ta.select();
      const ok = document.execCommand('copy');
      ta.remove();
      return ok;
    }
  }

  function formatOffline(tex, mathml, fmt) {
    const cleanTex = cleanLatexOffline(tex);
    if (fmt === 'mathml' && mathml) return mathml;
    if (fmt === 'latex_inline' && cleanTex) return `$${cleanTex}$`;
    if (fmt === 'latex_display' && cleanTex) return `\\[${cleanTex}\\]`;
    return cleanTex || mathml;
  }

  // Synchronously block native word-selection on the 2nd mousedown over a formula
  document.addEventListener(
    'mousedown',
    function (evt) {
      if (!wm2wConfig.enabled || evt.button !== 0 || evt.detail < 2) return;
      const root = findFormulaRoot(evt);
      if (!root) return;
      evt.preventDefault();
      evt.stopPropagation();
    },
    true
  );

  document.addEventListener(
    'dblclick',
    function (evt) {
      if (!wm2wConfig.enabled) return;
      const root = findFormulaRoot(evt);
      if (!root) return;

      // Synchronous preventDefault/stopPropagation BEFORE any async call
      evt.preventDefault();
      evt.stopPropagation();
      const sel = window.getSelection();
      if (sel) sel.removeAllRanges();

      const { tex, mathml, display } = extractFormulaData(root);
      if (!tex && !mathml) {
        showToast(root, '未提取到公式源码（可按 Alt+Q 截图识别）', true);
        return;
      }

      root.classList.add('wm2w-flash');
      setTimeout(() => root.classList.remove('wm2w-flash'), 450);

      chrome.runtime.sendMessage(
        {
          type: 'GRAB_FORMULA',
          payload: {
            tex,
            mathml,
            display,
            source: '网页双击',
            format_override: wm2wConfig.formatOverride || null,
          },
        },
        async (resp) => {
          if (resp && resp.desktop && resp.data && resp.data.ok) {
            showToast(root, `✓ 已复制 MathType 源码（${resp.data.format_label || resp.data.format}）`, false);
          } else {
            const offlineText = formatOffline(tex, mathml, wm2wConfig.formatOverride || 'latex_raw');
            const ok = await copyTextFallback(offlineText);
            showToast(
              root,
              ok ? '✓ 已复制公式源码（桌面端未启动，浏览器离线复制）' : '复制失败，请检查剪贴板权限',
              !ok
            );
          }
        }
      );
    },
    true
  );
})();
