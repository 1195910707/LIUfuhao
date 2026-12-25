'use strict';

(function () {
  if (window.__WM2W_BRIDGE_LOADED__) return;
  window.__WM2W_BRIDGE_LOADED__ = true;

  window.addEventListener('webmath2word-query-tex', function (evt) {
    const reqId = evt.detail && evt.detail.reqId;
    if (!reqId) return;
    const target = document.querySelector(`[data-wm2w-req="${reqId}"]`);
    if (!target) return;

    let tex = '';
    let display = false;

    try {
      // MathJax v3
      const mjx = window.MathJax;
      if (mjx && mjx.startup && mjx.startup.document && typeof mjx.startup.document.getMathItemsWithin === 'function') {
        const items = mjx.startup.document.getMathItemsWithin(target);
        if (items && items.length > 0) {
          tex = items[0].math || '';
          display = !!items[0].display;
        }
      }
      // MathJax v2
      if (!tex && mjx && mjx.Hub && typeof mjx.Hub.getJaxFor === 'function') {
        const jax = mjx.Hub.getJaxFor(target);
        if (jax && jax.originalText) {
          tex = jax.originalText;
          display = jax.root && jax.root.Get && jax.root.Get('display') === 'block';
        }
      }
    } catch (_err) {
      // Ignore page MathJax inspection errors
    }

    if (tex) {
      target.setAttribute('data-wm2w-tex', tex);
      target.setAttribute('data-wm2w-display', display ? '1' : '0');
    }
  });
})();
