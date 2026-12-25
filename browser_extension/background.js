'use strict';

const BRIDGE_BASE = 'http://127.0.0.1:17892';

async function injectIntoTab(tabId) {
  if (!tabId) return;
  try {
    await chrome.scripting.insertCSS({
      target: { tabId, allFrames: true },
      files: ['content.css'],
    });
  } catch (_e) {
    // Ignore restricted pages (chrome://, edge://, etc.)
  }
  try {
    await chrome.scripting.executeScript({
      target: { tabId, allFrames: true },
      files: ['page_bridge.js'],
      world: 'MAIN',
    });
    await chrome.scripting.executeScript({
      target: { tabId, allFrames: true },
      files: ['content.js'],
      world: 'ISOLATED',
    });
  } catch (_e) {
    // Ignore restricted pages
  }
}

chrome.runtime.onInstalled.addListener(() => {
  chrome.tabs.query({ url: ['http://*/*', 'https://*/*'] }, (tabs) => {
    for (const tab of tabs || []) {
      injectIntoTab(tab.id);
    }
  });
});

chrome.runtime.onMessage.addListener((msg, _sender, sendResponse) => {
  if (!msg || !msg.type) return false;

  if (msg.type === 'PING_DESKTOP') {
    fetch(`${BRIDGE_BASE}/api/ping`, { method: 'GET' })
      .then((res) => res.json())
      .then((data) => sendResponse({ connected: true, data }))
      .catch(() => sendResponse({ connected: false }));
    return true;
  }

  if (msg.type === 'GRAB_FORMULA') {
    fetch(`${BRIDGE_BASE}/api/grab_formula`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(msg.payload || {}),
    })
      .then((res) => res.json())
      .then((data) => sendResponse({ desktop: true, data }))
      .catch((err) => sendResponse({ desktop: false, error: String(err) }));
    return true;
  }

  if (msg.type === 'REINJECT_ACTIVE_TAB') {
    chrome.tabs.query({ active: true, currentWindow: true }, async (tabs) => {
      if (tabs && tabs[0]) {
        await injectIntoTab(tabs[0].id);
      }
      sendResponse({ ok: true });
    });
    return true;
  }

  return false;
});
