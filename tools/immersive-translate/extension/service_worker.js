// The extension never stores or receives OAuth access/refresh tokens.
const BASE = 'http://127.0.0.1:8765';
const IMAGE_CACHE_PREFIX = 'itImageTranslationCache:';
const IMAGE_CACHE_TTL_MS = 10 * 60 * 1000;
const IMAGE_CACHE_MAX_ENTRIES = 100;
const IMAGE_ASSISTANT_CONTEXT_KEY = 'itAssistantImageContext';
let loginOpening = null;

function cacheDigest(value) {
  let first = 2166136261;
  let second = 2166136261;
  for (let index = 0; index < value.length; index++) {
    const code = value.charCodeAt(index);
    first = Math.imul(first ^ code, 16777619);
    second = Math.imul(second ^ (code + index), 2246822519);
  }
  return `${first >>> 0}-${second >>> 0}-${value.length}`;
}

function imageCacheKey(origin, model, url) {
  return `${IMAGE_CACHE_PREFIX}${cacheDigest(`${origin}\n${model}\n${url}`)}`;
}

function validImageResult(result) {
  return result && Number.isFinite(result.width) && result.width > 0 &&
    Number.isFinite(result.height) && result.height > 0 && Array.isArray(result.lines) && result.lines.length <= 256;
}

async function readImageCache(origin, model, url) {
  const key = imageCacheKey(origin, model, url);
  const stored = await chrome.storage.local.get(key);
  const entry = stored[key];
  if (!entry || entry.origin !== origin || entry.model !== model || entry.url !== url ||
      !validImageResult(entry.result) || typeof entry.savedAt !== 'number' ||
      Date.now() - entry.savedAt > IMAGE_CACHE_TTL_MS) {
    if (entry) await chrome.storage.local.remove(key);
    return null;
  }
  return entry.result;
}

async function writeImageCache(origin, model, url, result) {
  if (!origin || !validImageResult(result)) return;
  const key = imageCacheKey(origin, model, url);
  await chrome.storage.local.set({ [key]: { origin, model, url, result, savedAt: Date.now() } });
  const all = await chrome.storage.local.get(null);
  const entries = Object.entries(all)
    .filter(([name, entry]) => name.startsWith(IMAGE_CACHE_PREFIX) && entry && typeof entry.savedAt === 'number')
    .sort((left, right) => right[1].savedAt - left[1].savedAt);
  const remove = entries.slice(IMAGE_CACHE_MAX_ENTRIES).map(([name]) => name);
  if (remove.length) await chrome.storage.local.remove(remove);
}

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

function isSidePanel(sender) {
  return sender.id === chrome.runtime.id &&
    sender.url === `chrome-extension://${chrome.runtime.id}/sidepanel.html`;
}

async function findHttpTabId(requestedTabId) {
  let tabId = Number.isInteger(requestedTabId) ? requestedTabId : null;
  if (!tabId) {
    const activeTabs = await chrome.tabs.query({ active: true });
    let tab = activeTabs.find(candidate => /^https?:\/\//.test(candidate.url || ''));
    if (!tab) {
      const tabs = await chrome.tabs.query({ windowType: 'normal' });
      tab = tabs.find(candidate => candidate.active && /^https?:\/\//.test(candidate.url || '')) ||
        tabs.find(candidate => /^https?:\/\//.test(candidate.url || ''));
    }
    tabId = tab?.id;
  }
  if (!tabId) throw new Error('no_active_tab');
  return tabId;
}

async function sendPageMessage(tabId, message) {
  let page;
  try {
    page = await chrome.tabs.sendMessage(tabId, message);
  } catch (_) {
    try {
      await ensureFloatingInTab(tabId);
      page = await chrome.tabs.sendMessage(tabId, message);
    } catch (_) {
      throw new Error('page_context_unavailable');
    }
  }
  return page;
}

async function readPageContext(requestedTabId) {
  const tabId = await findHttpTabId(requestedTabId);
  const page = await sendPageMessage(tabId, { type: 'PAGE_CONTEXT' });
  if (!page?.page || typeof page.page.content !== 'string' || !page.page.content.trim()) {
    throw new Error('page_context_unavailable');
  }
  return page.page;
}

async function selectedModel() {
  const { model, modelExplicit } = await chrome.storage.local.get(['model', 'modelExplicit']);
  return model === 'gpt-6.1-sol' && modelExplicit !== true ? null : (model || null);
}

function isSafeSourceUrl(value) {
  try {
    const url = new URL(value);
    const host = url.hostname.toLowerCase();
    return ['http:', 'https:'].includes(url.protocol) && !url.username && !url.password &&
      !['localhost', '127.0.0.1', '[::1]'].includes(host) &&
      !host.endsWith('.local') && !host.endsWith('.internal');
  } catch (_) {
    return false;
  }
}

function delay(milliseconds) {
  return new Promise(resolve => setTimeout(resolve, milliseconds));
}

async function waitForTabReady(tabId) {
  for (let attempt = 0; attempt < 120; attempt += 1) {
    try {
      const tab = await chrome.tabs.get(tabId);
      if (tab.status === 'complete') return tab;
    } catch (_) {
      throw new Error('source_tab_closed');
    }
    await delay(100);
  }
  throw new Error('source_load_timeout');
}

async function readSourceContexts(sources) {
  if (!Array.isArray(sources) || sources.length < 2 || sources.length > 3 ||
      sources.some(source => !source || !isSafeSourceUrl(source.href))) {
    throw new Error('invalid_source_selection');
  }
  const tabIds = [];
  const contexts = [];
  try {
    for (const source of sources) {
      const tab = await chrome.tabs.create({ url: source.href, active: false });
      tabIds.push(tab.id);
      await waitForTabReady(tab.id);
      await ensureFloatingInTab(tab.id);
      const page = await readPageContext(tab.id);
      contexts.push({
        title: page.title || source.text || source.href,
        url: page.url || source.href,
        content: page.content.slice(0, 6000),
      });
    }
    return contexts;
  } finally {
    await Promise.all(tabIds.map(tabId => chrome.tabs.remove(tabId).catch(() => {})));
  }
}

async function readSelectedTabContexts(tabIds) {
  if (!Array.isArray(tabIds) || tabIds.length < 2 || tabIds.length > 5 ||
      tabIds.some(tabId => !Number.isInteger(tabId))) {
    throw new Error('invalid_tab_selection');
  }
  const tabs = await Promise.all(tabIds.map(tabId => chrome.tabs.get(tabId)));
  if (tabs.some(tab => !/^https?:\/\//.test(tab.url || ''))) {
    throw new Error('invalid_tab_selection');
  }
  const contexts = [];
  for (const tab of tabs) {
    const page = await readPageContext(tab.id);
    contexts.push({
      title: page.title || tab.title || tab.url,
      url: page.url || tab.url,
      content: page.content.slice(0, 6000),
    });
  }
  return contexts;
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
    case 'UNDERSTAND_PAGE':
    case 'RESEARCH_PAGE':
    case 'REVIEW_SEARCH_RESULTS': {
      if (!isSidePanel(sender)) return { error: 'forbidden' };
      try {
        const page = await readPageContext(message.tabId);
        const path = message.type === 'RESEARCH_PAGE' ? '/research-plan' :
          message.type === 'REVIEW_SEARCH_RESULTS' ? '/review-sources' : '/understand';
        const result = await request(path, { body: { page, model: await selectedModel() } });
        if (message.type === 'REVIEW_SEARCH_RESULTS') return { ...result, links: page.links };
        if (message.type === 'UNDERSTAND_PAGE') return { ...result, page };
        return result;
      } catch (error) {
        if (error.message === 'no_active_tab' || error.message === 'page_context_unavailable') {
          return { error: error.message };
        }
        if (error.status === 401) {
          await openLogin();
          return { error: 'login_opened' };
        }
        throw error;
      }
    }
    case 'ANSWER_PAGE': {
      if (!isSidePanel(sender)) return { error: 'forbidden' };
      try {
        const page = message.page && typeof message.page === 'object'
          ? message.page : await readPageContext(message.tabId);
        return await request('/answer', { body: {
          page,
          question: message.question,
          selection: message.selection || '',
          history: Array.isArray(message.history) ? message.history : [],
          mode: message.mode || 'answer',
          model: await selectedModel(),
        } });
      } catch (error) {
        if (error.message === 'no_active_tab' || error.message === 'page_context_unavailable') {
          return { error: error.message };
        }
        if (error.status === 401) {
          await openLogin();
          return { error: 'login_opened' };
        }
        throw error;
      }
    }
    case 'GET_SELECTION':
    case 'HIGHLIGHT_QUOTE': {
      if (!isSidePanel(sender)) return { error: 'forbidden' };
      if (message.type === 'HIGHLIGHT_QUOTE' &&
          (typeof message.quote !== 'string' || !message.quote.trim() || message.quote.length > 2000)) {
        return { error: 'invalid_quote' };
      }
      try {
        const tabId = await findHttpTabId(message.tabId);
        const response = await sendPageMessage(tabId, message.type === 'GET_SELECTION'
          ? { type: 'GET_SELECTION' }
          : { type: 'HIGHLIGHT_QUOTE', quote: message.quote });
        return message.type === 'GET_SELECTION'
          ? { selection: response?.text || '' }
          : { highlighted: response?.highlighted === true };
      } catch (error) {
        if (error.message === 'no_active_tab' || error.message === 'page_context_unavailable') {
          return { error: error.message };
        }
        throw error;
      }
    }
    case 'COMPARE_SOURCES': {
      if (!isSidePanel(sender)) return { error: 'forbidden' };
      try {
        const sources = await readSourceContexts(message.sources);
        const result = await request('/compare-sources', {
          body: { sources, model: await selectedModel() },
        });
        return { ...result, sources: sources.map(source => ({ title: source.title, url: source.url })) };
      } catch (error) {
        if (error.status === 401) {
          await openLogin();
          return { error: 'login_opened' };
        }
        throw error;
      }
    }
    case 'COMPARE_TABS': {
      if (!isSidePanel(sender)) return { error: 'forbidden' };
      try {
        const sources = await readSelectedTabContexts(message.tabIds);
        const result = await request('/compare-sources', {
          body: { sources, model: await selectedModel() },
        });
        return { ...result, sources: sources.map(source => ({ title: source.title, url: source.url })) };
      } catch (error) {
        if (error.message === 'invalid_tab_selection' || error.message === 'page_context_unavailable') {
          return { error: error.message };
        }
        if (error.status === 401) {
          await openLogin();
          return { error: 'login_opened' };
        }
        throw error;
      }
    }
    case 'TRANSLATE_VISIBLE_IMAGE': {
      if (!sender.tab || sender.frameId !== 0 || sender.id !== chrome.runtime.id) return { error: 'forbidden' };
      if (message.enabled !== true) return { error: 'forbidden' };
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
      return fetchImageTranslation(image.href, true, page.origin);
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
  chrome.contextMenus.create({ id: 'understand-selected-image', title: '理解这张图片', contexts: ['image'] });
  const activeTabs = await chrome.tabs.query({ active: true });
  await Promise.all(activeTabs.filter(tab => tab.id).map(tab => ensureFloatingInTab(tab.id)));
});

chrome.tabs.onActivated.addListener(({ tabId }) => {
  ensureFloatingInTab(tabId);
});

async function translateSelectedImage(src, tabId, pageUrl) {
  const notify = async message => {
    try { await chrome.tabs.sendMessage(tabId, message); } catch (_) { /* tab closed */ }
  };
  await notify({ type: 'IMAGE_PANEL', status: 'loading' });
  try {
    const pageOrigin = new URL(pageUrl).origin;
    const data = await fetchImageTranslation(src, false, pageOrigin);
    await notify({ type: 'IMAGE_PANEL', status: 'done', lines: data.lines || [] });
  } catch (error) {
    if (error.status === 401) {
      try { await openLogin(); } catch (_) { /* show error in panel */ }
    }
    await notify({ type: 'IMAGE_PANEL', status: 'error', error: error.message });
  }
}

async function downloadImageBase64(src, automatic) {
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
  return btoa(binary);
}

async function fetchImageTranslation(src, automatic, pageOrigin = null) {
  const url = new URL(src);
  if (!['http:', 'https:'].includes(url.protocol)) throw new Error('unsupported_image');
  const { model, modelExplicit } = await chrome.storage.local.get(['model', 'modelExplicit']);
  const selected = model === 'gpt-6.1-sol' && modelExplicit !== true ? null : (model || null);
  const modelTag = selected || 'auto';
  if (pageOrigin) {
    const cached = await readImageCache(pageOrigin, modelTag, url.href);
    if (cached) return cached;
  }
  const result = await request('/translate-image', {
    body: { image: await downloadImageBase64(url.href, automatic), model: selected },
  });
  if (pageOrigin) await writeImageCache(pageOrigin, modelTag, url.href, result);
  return result;
}

async function fetchImageOcr(src, automatic = false) {
  return request('/ocr-image', { body: { image: await downloadImageBase64(src, automatic) } });
}

async function storeImageAssistantContext(context) {
  const storage = chrome.storage.session || chrome.storage.local;
  await storage.set({ [IMAGE_ASSISTANT_CONTEXT_KEY]: context });
}

async function understandSelectedImage(src, tabId, pageUrl) {
  try {
    const data = await fetchImageOcr(src, false);
    await storeImageAssistantContext({
      tabId, pageUrl, imageUrl: src, lines: data.lines || [], createdAt: Date.now(),
    });
    try { await chrome.sidePanel.open({ tabId }); } catch (_) { /* user can open the panel manually */ }
  } catch (error) {
    if (error.status === 401) {
      try { await openLogin(); } catch (_) { /* show no credentials or token */ }
    }
  }
}

function handleImageMenuClick(info, tab) {
  if (info.menuItemId === 'translate-selected-image' && info.srcUrl && tab?.id) {
    return translateSelectedImage(info.srcUrl, tab.id, tab.url);
  }
  if (info.menuItemId === 'understand-selected-image' && info.srcUrl && tab?.id) {
    return understandSelectedImage(info.srcUrl, tab.id, tab.url);
  }
}

chrome.contextMenus.onClicked.addListener(handleImageMenuClick);
