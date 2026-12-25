'use strict';

document.addEventListener('DOMContentLoaded', () => {
  const statusEl = document.getElementById('status');
  const chkEnabled = document.getElementById('chkEnabled');
  const selFormat = document.getElementById('selFormat');

  chrome.storage.local.get({ enabled: true, formatOverride: '' }, (cfg) => {
    chkEnabled.checked = !!cfg.enabled;
    selFormat.value = cfg.formatOverride || '';
  });

  chkEnabled.addEventListener('change', () => {
    chrome.storage.local.set({ enabled: chkEnabled.checked });
  });

  selFormat.addEventListener('change', () => {
    chrome.storage.local.set({ formatOverride: selFormat.value });
  });

  chrome.runtime.sendMessage({ type: 'PING_DESKTOP' }, (resp) => {
    if (resp && resp.connected) {
      statusEl.className = 'status ok';
      statusEl.textContent = '● 桌面端已连接（127.0.0.1:17892）';
    } else {
      statusEl.className = 'status';
      statusEl.textContent = '○ 桌面端未启动（将使用浏览器离线复制）';
    }
  });
});
