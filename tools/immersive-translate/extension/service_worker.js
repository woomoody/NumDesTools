// The extension never stores or receives OAuth access/refresh tokens.
const BASE = 'http://127.0.0.1:8765';
let loginOpening = null;

async function request(path, options = {}) {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), 125000);
  try {
    const response = await fetch(BASE + path, {
      method: options.body ? 'POST' : 'GET',
      headers: options.body ? { 'Content-Type': 'application/json' } : {},
      body: options.body ? JSON.stringify(options.body) : undefined,
      credentials: 'omit',
      cache: 'no-store',
      signal: controller.signal,
    });
    const data = await response.json();
    if (!response.ok) {
      const error = new Error(data.error || 'provider_unavailable');
      error.status = response.status;
      throw error;
    }
    return data;
  } catch (error) {
    if (error instanceof TypeError || error.name === 'AbortError') {
      throw new Error('service_offline');
    }
    throw error;
  } finally {
    clearTimeout(timer);
  }
}

async function openLogin() {
  if (!loginOpening) {
    loginOpening = (async () => {
      const data = await request('/auth/start', { body: {} });
      const url = new URL(data.url);
      if (url.origin !== 'https://auth.openai.com' || url.pathname !== '/api/accounts/authorize') {
        throw new Error('invalid_auth_destination');
      }
      await chrome.tabs.create({ url: data.url });
      return { login_opened: true };
    })().finally(() => { loginOpening = null; });
  }
  return loginOpening;
}

function isPopup(sender) {
  return sender.id === chrome.runtime.id &&
    sender.url === `chrome-extension://${chrome.runtime.id}/popup.html`;
}

async function dispatch(message, sender) {
  switch (message?.type) {
    case 'STATUS':
      return request('/status', { body: {} });
    case 'MODELS':
      if (!isPopup(sender)) return { error: 'forbidden' };
      return request('/models', { body: {} });
    case 'LOGIN':
      if (!isPopup(sender)) return { error: 'forbidden' };
      return openLogin();
    case 'LOGOUT':
      if (!isPopup(sender)) return { error: 'forbidden' };
      return request('/logout', { body: {} });
    case 'TRANSLATE_VISIBLE_IMAGE': {
      if (!sender.tab || sender.frameId !== 0 || sender.id !== chrome.runtime.id) return { error: 'forbidden' };
      let page, image;
      try { page = new URL(sender.tab.url); image = new URL(message.url); } catch (_) { return { error: 'forbidden' }; }
      const host = image.hostname.toLowerCase();
      const approvedCdn = page.protocol === 'https:' && ['pathofexile.com', 'www.pathofexile.com'].includes(page.hostname)
        && image.protocol === 'https:' && host === 'web.poecdn.com';
      if (!['http:', 'https:'].includes(page.protocol) || !['http:', 'https:'].includes(image.protocol) ||
          image.username || image.password || image.search || image.hash || host === 'localhost' ||
          host.endsWith('.localhost') || host.endsWith('.local') || host.endsWith('.internal') ||
          !host.includes('.') || /^\d/.test(host) || host.includes(':') ||
          (image.origin !== page.origin && !approvedCdn)) return { error: 'forbidden' };
      const saved = await chrome.storage.local.get([`siteEnabled:${page.origin}`, 'imageAutoEnabled']);
      if (saved[`siteEnabled:${page.origin}`] !== true || saved.imageAutoEnabled === false) return { error: 'forbidden' };
      return fetchImageTranslation(image.href, true);
    }
    case 'TRANSLATE': {
      if (!sender.tab || !/^https?:\/\//.test(sender.tab.url || '')) return { error: 'forbidden' };
      const texts = message.texts;
      if (!Array.isArray(texts) || texts.length < 1 || texts.length > 8 ||
          texts.some(text => typeof text !== 'string' || !text.trim() || text.length > 1500) ||
          texts.reduce((length, text) => length + text.length, 0) > 5000) {
        return { error: 'invalid_input' };
      }
      const { model, modelExplicit } = await chrome.storage.local.get(['model', 'modelExplicit']);
      // Early versions stored sol even when the user never selected a model.
      const selected = model === 'gpt-6.1-sol' && modelExplicit !== true ? null : (model || null);
      try {
        const data = await request('/translate', { body: { texts, model: selected } });
        if (!Array.isArray(data.translations) || data.translations.length !== texts.length) {
          throw new Error('translation_count_mismatch');
        }
        return data;
      } catch (error) {
        if (error.status === 401) {
          await openLogin();
          return { error: 'login_opened' };
        }
        throw error;
      }
    }
    default:
      return { error: 'unknown_message' };
  }
}

chrome.runtime.onMessage.addListener((message, sender, respond) => {
  dispatch(message, sender).then(respond).catch(error => {
    respond({ error: error.message === 'service_offline' ? 'service_offline' : 'translation_failed' });
  });
  return true;
});

// Manifest scripts run on new navigation; existing tabs need a one-time injection.
async function ensureFloatingInTab(tabId) {
  try {
    const tab = await chrome.tabs.get(tabId);
    if (!/^https?:\/\//.test(tab.url || '')) return;
    await chrome.scripting.executeScript({ target: { tabId }, files: ['visible_image_overlay.js', 'content.js'] });
  } catch (_) {
    // Restricted/internal tabs or sites whose access was denied by the user.
  }
}

chrome.runtime.onInstalled.addListener(async () => {
  chrome.contextMenus.create({ id: 'translate-selected-image', title: '翻译这张图片', contexts: ['image'] });
  const activeTabs = await chrome.tabs.query({ active: true });
  await Promise.all(activeTabs.filter(tab => tab.id).map(tab => ensureFloatingInTab(tab.id)));
});

chrome.tabs.onActivated.addListener(({ tabId }) => {
  ensureFloatingInTab(tabId);
});

async function translateSelectedImage(src, tabId) {
  const notify = async message => {
    try { await chrome.tabs.sendMessage(tabId, message); } catch (_) { /* tab closed */ }
  };
  await notify({ type: 'IMAGE_PANEL', status: 'loading' });
  try {
    const data = await fetchImageTranslation(src, false);
    await notify({ type: 'IMAGE_PANEL', status: 'done', lines: data.lines || [] });
  } catch (error) {
    if (error.status === 401) {
      try { await openLogin(); } catch (_) { /* show error in panel */ }
    }
    await notify({ type: 'IMAGE_PANEL', status: 'error', error: error.message });
  }
}

async function fetchImageTranslation(src, automatic) {
    const url = new URL(src);
    if (!['http:', 'https:'].includes(url.protocol)) throw new Error('unsupported_image');
    const response = await fetch(url.href, { credentials: 'omit', referrerPolicy: 'no-referrer',
      redirect: automatic ? 'error' : 'follow', cache: 'no-store', signal: AbortSignal.timeout(30000) });
    if (!response.ok || !/^image\/(png|jpeg|webp|bmp|gif)(;|$)/i.test(response.headers.get('content-type') || '')) {
      throw new Error('image_fetch_failed');
    }
    const reader = response.body.getReader();
    const chunks = [];
    let size = 0;
    while (true) {
      const { value, done } = await reader.read();
      if (done) break;
      size += value.length;
      if (size > 8 * 1024 * 1024) { await reader.cancel(); throw new Error('image_too_large'); }
      chunks.push(value);
    }
    let binary = '';
    for (const chunk of chunks) {
      for (let start = 0; start < chunk.length; start += 8192) binary += String.fromCharCode(...chunk.subarray(start, start + 8192));
    }
    const { model, modelExplicit } = await chrome.storage.local.get(['model', 'modelExplicit']);
    const selected = model === 'gpt-6.1-sol' && modelExplicit !== true ? null : (model || null);
    return request('/translate-image', { body: { image: btoa(binary), model: selected } });
}

function handleImageMenuClick(info, tab) {
  if (info.menuItemId === 'translate-selected-image' && info.srcUrl && tab?.id) {
    return translateSelectedImage(info.srcUrl, tab.id);
  }
}

chrome.contextMenus.onClicked.addListener(handleImageMenuClick);
