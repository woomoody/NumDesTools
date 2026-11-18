// Persistent, opt-in bilingual reader. No page text leaves the tab until enabled.
(() => {
  if (window.__itBilingualController) {
    window.__itBilingualController.ensureHost();
    return;
  }
  if (!document.documentElement) return;

  const SELECTOR = 'p, h1, h2, h3, li, blockquote, div, a, button, span[data-it-source-segment]';
  const EXCLUDED = 'form, pre, code, input, textarea, select, [contenteditable], [aria-hidden="true"], #it-root, .it-translation, .it-loading';
  const SMART_EXCLUDED = 'nav, footer, header, button';
  const BLOCK_CHILDREN = 'p, h1, h2, h3, li, blockquote, div, section, article, main, ul, ol, table, nav, footer, header, aside, form, pre, code, button, input, textarea, select';
  const TRANSLATION_STYLE = 'background:transparent;border:0;padding:0;margin:4px 0 12px;font:0.94em/1.5 system-ui,sans-serif;white-space:pre-wrap';
  const records = new Map();
  const visible = new Set();
  const cache = new Map();
  const CACHE_PREFIX = 'itTranslationCache:';
  const IMAGE_CACHE_PREFIX = 'itImageTranslationCache:';
  const CACHE_TTL_MS = 10 * 60 * 1000;
  const CACHE_MAX_ENTRIES = 300;
  const IMAGE_CACHE_MAX_ENTRIES = 100;
  const imageCache = new Map();
  const inFlightTexts = new Set();
  const MAX_BATCH_ITEMS = 2;
  const MAX_CONCURRENT_BATCHES = 4;
  const PUMP_DELAY_MS = 30;
  let enabled = false;
  let ctrlAEnabled = true;
  let inFlight = 0;
  let pumpTimer = 0;
  let scanTimer = 0;
  let lastToggle = 0;
  let generation = 0;
  let pageScope = 'smart';
  const siteScopeKey = `siteScope:${location.origin}`;
  let userChangedScope = false;
  let cacheModel = 'auto';
  let cacheReady = false;
  let cacheLoadPromise = Promise.resolve();
  let textBatchCompleted = false;
  const spinnerStyle = document.createElement('style');
  spinnerStyle.id = 'it-loading-spinner-style';
  spinnerStyle.textContent = '@keyframes it-translation-spin{to{transform:rotate(360deg)}}';
  (document.head || document.documentElement).append(spinnerStyle);
  const assistantStyle = document.createElement('style');
  assistantStyle.id = 'it-assistant-highlight-style';
  assistantStyle.textContent = '.it-assistant-highlight{outline:3px solid #f59e0b!important;outline-offset:4px!important;background:#fff3b0!important;transition:outline-color .15s,background .15s!important}';
  (document.head || document.documentElement).append(assistantStyle);
  let assistantHighlightTimer = 0;

  const host = document.createElement('div');
  host.id = 'it-root';
  host.style.cssText = 'position:fixed;right:10px;top:45%;z-index:2147483647;pointer-events:none';
  const shadow = host.attachShadow({ mode: 'open' });
  const css = document.createElement('style');
  css.textContent = 'button{pointer-events:auto;width:46px;height:46px;border:0;border-radius:50%;background:#236d89;color:#fff;font:700 17px system-ui;box-shadow:0 3px 12px #0004;cursor:pointer;transition:transform .15s,background .15s}button:hover{transform:scale(1.08)}button[aria-pressed="true"]{background:#2d915f}button[data-loading="true"]{box-shadow:0 0 0 3px #a5dabe,0 3px 12px #0004}#it-tip{pointer-events:none;position:absolute;right:54px;top:5px;width:max-content;max-width:240px;border-radius:6px;background:#22364b;color:#fff;padding:7px 10px;font:12px/1.4 system-ui;box-shadow:0 3px 12px #0003}#it-tip[hidden]{display:none}';
  const button = document.createElement('button');
  button.id = 'it-floating';
  button.type = 'button';
  button.textContent = '译';
  button.setAttribute('aria-label', '开启双语翻译');
  button.setAttribute('aria-pressed', 'false');
  button.title = '切换双语翻译（Ctrl+A 或 Alt+A）';
  const tip = document.createElement('div');
  tip.id = 'it-tip';
  tip.setAttribute('role', 'status');
  tip.hidden = true;
  const imagePanel = document.createElement('section');
  imagePanel.id = 'it-image-panel';
  imagePanel.hidden = true;
  imagePanel.setAttribute('aria-label', '图片翻译结果');
  const imageStyle = document.createElement('style');
  imageStyle.textContent = '#it-image-panel{pointer-events:auto;position:fixed;right:20px;top:20px;width:min(420px,calc(100vw - 40px));max-height:75vh;overflow:auto;box-sizing:border-box;padding:16px;background:#f8fafc;color:#15283a;border:1px solid #9ab0bf;border-radius:10px;box-shadow:0 5px 25px #0008;font:14px/1.5 system-ui,sans-serif}#it-image-panel[hidden]{display:none}#it-image-close{float:right;pointer-events:auto;width:auto;height:auto;border:0;border-radius:4px;padding:2px 8px;background:#d9e5ed;color:#15283a;font:16px system-ui;box-shadow:none}#it-image-panel p{margin:8px 0;color:#415769}#it-image-panel strong{display:block;color:#123d35;font-weight:600;white-space:pre-wrap}';
  const imageClose = document.createElement('button');
  imageClose.id = 'it-image-close';
  imageClose.type = 'button';
  imageClose.textContent = '×';
  imageClose.setAttribute('aria-label', '关闭图片翻译');
  imageClose.addEventListener('click', () => { imagePanel.hidden = true; });
  const imageTitle = document.createElement('b');
  imageTitle.textContent = '图片翻译';
  const imageBody = document.createElement('div');
  imagePanel.append(imageClose, imageTitle, imageBody);
  shadow.append(css, imageStyle, tip, button, imagePanel);
  const presence = new MutationObserver(() => {
    if (!host.isConnected) ensureHost();
  });
  function ensureHost() {
    if (host.isConnected) return;
    (document.body || document.documentElement).appendChild(host);
    presence.disconnect();
    presence.observe(document.documentElement, { childList: true });
    if (document.body) presence.observe(document.body, { childList: true });
  }
  ensureHost();

  const send = message => new Promise(resolve => {
    chrome.runtime.sendMessage(message, response => {
      resolve(chrome.runtime.lastError ? { error: 'service_offline' } : (response || { error: 'service_offline' }));
    });
  });

  let autoImageEnabled = false;
  const visibleImages = typeof globalThis.createVisibleImageOverlay === 'function'
    ? globalThis.createVisibleImageOverlay({
      translate: async url => {
        const result = await send({ type: 'TRANSLATE_VISIBLE_IMAGE', url, enabled: true });
        if (result.error) throw new Error(result.error);
        return result;
      },
      getCached: url => imageCache.get(url),
      setCached: (url, result) => {
        imageCache.set(url, result);
        persistImageTranslation(url, result);
      },
      maxImages: 4,
    }) : null;
  function syncImages() {
    if (enabled && autoImageEnabled) maybeStartImages();
    else visibleImages?.disable();
  }

  function selectedModel(settings) {
    return settings.model === 'gpt-6.1-sol' && settings.modelExplicit !== true
      ? 'auto' : (settings.model || 'auto');
  }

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

  function cacheKey(source) {
    return `${CACHE_PREFIX}${cacheDigest(`${location.origin}\n${cacheModel}\n${pageScope}\n${source}`)}`;
  }

  function imageCacheKey(url) {
    return `${IMAGE_CACHE_PREFIX}${cacheDigest(`${location.origin}\n${cacheModel}\n${url}`)}`;
  }

  function validImageResult(result) {
    return result && Number.isFinite(result.width) && result.width > 0 &&
      Number.isFinite(result.height) && result.height > 0 && Array.isArray(result.lines) && result.lines.length <= 256;
  }

  async function hydrateImageTranslationCache() {
    const all = await chrome.storage.local.get(null);
    const now = Date.now();
    const entries = [];
    const remove = [];
    imageCache.clear();
    for (const [key, entry] of Object.entries(all)) {
      if (!key.startsWith(IMAGE_CACHE_PREFIX)) continue;
      if (!entry || typeof entry.origin !== 'string' || typeof entry.url !== 'string' ||
          !validImageResult(entry.result) || typeof entry.savedAt !== 'number' ||
          now - entry.savedAt > CACHE_TTL_MS) {
        remove.push(key);
        continue;
      }
      entries.push({ key, entry });
      if (entry.origin === location.origin && entry.model === cacheModel) imageCache.set(entry.url, entry.result);
    }
    entries.sort((left, right) => right.entry.savedAt - left.entry.savedAt);
    remove.push(...entries.slice(IMAGE_CACHE_MAX_ENTRIES).map(item => item.key));
    if (remove.length) await chrome.storage.local.remove([...new Set(remove)]);
  }

  async function hydrateTranslationCache() {
    const all = await chrome.storage.local.get(null);
    const now = Date.now();
    const entries = [];
    const remove = [];
    cache.clear();
    for (const [key, entry] of Object.entries(all)) {
      if (!key.startsWith(CACHE_PREFIX)) continue;
      if (!entry || typeof entry.source !== 'string' || typeof entry.translation !== 'string' ||
          typeof entry.savedAt !== 'number' || now - entry.savedAt > CACHE_TTL_MS) {
        remove.push(key);
        continue;
      }
      entries.push({ key, entry });
      if (entry.origin === location.origin && entry.model === cacheModel && entry.scope === pageScope) {
        cache.set(entry.source, entry.translation);
      }
    }
    entries.sort((left, right) => right.entry.savedAt - left.entry.savedAt);
    remove.push(...entries.slice(CACHE_MAX_ENTRIES).map(item => item.key));
    await hydrateImageTranslationCache();
    if (remove.length) await chrome.storage.local.remove([...new Set(remove)]);
    cacheReady = true;
  }

  function refreshTranslationCache() {
    cacheReady = false;
    cacheLoadPromise = hydrateTranslationCache().catch(() => { cacheReady = true; });
    return cacheLoadPromise;
  }

  function persistTranslation(source, translation) {
    if (!source || !translation) return;
    chrome.storage.local.set({ [cacheKey(source)]: {
      origin: location.origin,
      model: cacheModel,
      scope: pageScope,
      source,
      translation,
      savedAt: Date.now(),
    } }).catch(() => {});
  }

  function persistImageTranslation(url, result) {
    if (!url || !validImageResult(result)) return;
    chrome.storage.local.set({ [imageCacheKey(url)]: {
      origin: location.origin,
      model: cacheModel,
      url,
      result,
      savedAt: Date.now(),
    } }).catch(() => {});
  }

  function hasVisibleTextPending() {
    for (const element of visible) {
      const record = records.get(element);
      if (record && (record.status === 'idle' || record.status === 'working')) return true;
    }
    return false;
  }

  function maybeStartImages() {
    if (!cacheReady) {
      cacheLoadPromise.then(() => { if (enabled) maybeStartImages(); });
      return;
    }
    if (!enabled || !autoImageEnabled || !visibleImages || (records.size > 0 && !textBatchCompleted) ||
        inFlight || hasVisibleTextPending()) return;
    visibleImages.enable();
  }

  function showTip(message, duration = 3500) {
    tip.textContent = message;
    tip.hidden = false;
    clearTimeout(showTip.timer);
    if (duration) showTip.timer = setTimeout(() => { tip.hidden = true; }, duration);
  }

  function sourceRoot() {
    return document.body;
  }

  function eligible(element) {
    if (!element.matches?.(SELECTOR) || element.closest(EXCLUDED)) return null;
    if (!element.matches('[data-it-source-segment]') && element.closest('[data-it-source-segment]')) return null;
    if (pageScope === 'smart' && element.closest(SMART_EXCLUDED)) return null;
    if (pageScope === 'smart' && /(^|[\s_-])(username|user-name|author|date|timestamp|viewers)([\s_-]|$)/i.test(String(element.className))) return null;
    if ((element.matches('li, blockquote')) && element.querySelector('p, li')) return null;
    if (element.matches('div')) {
      let directLength = 0;
      for (const child of element.childNodes) {
        if (child.nodeType === Node.TEXT_NODE) directLength += child.textContent.trim().length;
        if (directLength >= 8) break;
      }
      if (directLength < 8 || element.querySelector(BLOCK_CHILDREN)) return null;
    }
    if (element.matches('a')) {
      const container = element.parentElement?.closest('p, h1, h2, h3, li, blockquote, div');
      if (container && eligible(container)) return null;
      if (element.querySelector('img, svg, video, iframe')) return null;
    }
    if (!element.getClientRects().length) return null;
    const text = element.textContent.trim();
    return text.length >= (pageScope === 'all' ? 3 : 8) && text.length <= 1500 ? text : null;
  }

  function alignTranslation(record, node) {
    const originalStyle = getComputedStyle(record.element);
    const originalMargin = parseFloat(originalStyle.marginBottom) || 0;
    node.style.marginTop = record.anchor !== record.element ? '4px' : `${4 - Math.min(Math.max(originalMargin, 0), 96)}px`;
    node.style.color = originalStyle.color;
    node.style.opacity = '0.85';
    if (record.element.matches('li')) node.style.marginLeft = '1.25em';
  }

  function showLoading(node) {
    const inline = node.tagName === 'SPAN';
    node.className = 'it-loading';
    node.setAttribute('role', 'status');
    node.setAttribute('aria-label', '正在翻译');
    node.title = '正在翻译';
    node.style.cssText = inline
      ? 'display:inline-flex;align-items:center;vertical-align:middle;margin:0 0 0 .3em;color:#577187'
      : 'display:flex;align-items:center;min-height:20px;margin:3px 0 8px;color:#577187';
    node.replaceChildren();
    const spinner = document.createElement('span');
    spinner.className = 'it-loading-spinner';
    spinner.setAttribute('aria-hidden', 'true');
    spinner.style.cssText = 'box-sizing:border-box;display:inline-block;width:13px;height:13px;flex:none;border:2px solid currentColor;border-right-color:transparent;border-radius:50%;animation:it-translation-spin .72s linear infinite';
    node.append(spinner);
  }

  function safeLink(source, label) {
    const raw = source.getAttribute('href');
    if (!raw) return null;
    let url;
    try { url = new URL(raw, document.baseURI); } catch (_) { return null; }
    if (!['http:', 'https:', 'mailto:'].includes(url.protocol)) return null;
    const link = document.createElement('a');
    link.setAttribute('href', raw);
    if (source.target === '_blank') {
      link.target = '_blank';
      link.rel = 'noopener noreferrer';
    }
    link.textContent = label;
    return link;
  }

  function linkedInput(element, source) {
    if (source.includes('[[[IT_LINK_')) return { text: source, links: [] };
    const originals = [...element.querySelectorAll('a[href]')];
    if (!originals.length || originals.length > 12) return { text: source, links: [] };
    const clone = element.cloneNode(true);
    const copies = [...clone.querySelectorAll('a[href]')];
    const links = [];
    copies.forEach((copy, i) => {
      const label = copy.textContent.trim();
      if (!label || !safeLink(originals[i], label)) return;
      const index = links.length;
      links.push(originals[i]);
      copy.replaceWith(document.createTextNode(`[[[IT_LINK_${index}]]]${copy.textContent}[[[/IT_LINK_${index}]]]`));
    });
    const marked = clone.textContent.trim();
    return links.length && marked.length <= 1500 ? { text: marked, links } : { text: source, links: [] };
  }

  function renderTranslation(record, node, translation) {
    node.replaceChildren();
    if (record.element.matches('a[href]')) {
      const link = safeLink(record.element, translation);
      if (link) { node.append(link); return; }
    }
    if (!record.links.length) { node.textContent = translation; return; }
    const pattern = /\[\[\[IT_LINK_(\d+)\]\]\]([\s\S]*?)\[\[\[\/IT_LINK_\1\]\]\]/g;
    const matches = [...translation.matchAll(pattern)];
    const indices = matches.map(match => Number(match[1]));
    if (matches.length === record.links.length && new Set(indices).size === record.links.length &&
        indices.every(index => index < record.links.length) &&
        !translation.replace(pattern, '').includes('[[[IT_LINK_')) {
      let end = 0;
      for (const match of matches) {
        node.append(document.createTextNode(translation.slice(end, match.index)));
        const link = safeLink(record.links[Number(match[1])], match[2]);
        if (link) node.append(link); else node.append(document.createTextNode(match[2]));
        end = match.index + match[0].length;
      }
      node.append(document.createTextNode(translation.slice(end)));
      return;
    }
    node.append(document.createTextNode(translation.replace(/\[\[\[\/?IT_LINK_\d+\]\]\]/g, '')));
    node.append(document.createTextNode('  链接：'));
    record.links.forEach((source, index) => {
      const link = safeLink(source, source.textContent.trim());
      if (link) {
        if (index) node.append(document.createTextNode(' · '));
        node.append(link);
      }
    });
  }

  function translationAnchor(element) {
    const style = getComputedStyle(element);
    const shifted = style.position === 'relative' && ['top', 'right', 'bottom', 'left'].some(side => {
      const value = style[side];
      return value !== 'auto' && Number.parseFloat(value) !== 0;
    });
    if (style.position !== 'absolute' && !shifted) return element;
    let boundary = null;
    for (let parent = element.parentElement, depth = 0;
         parent && parent !== document.body && parent !== document.documentElement && depth < 8;
         parent = parent.parentElement, depth++) {
      const height = String(parent.computedStyleMap?.().get('height') || 'auto');
      const maxHeight = String(parent.computedStyleMap?.().get('max-height') || 'none');
      const overflow = getComputedStyle(parent).overflowY;
      const constrained = height !== 'auto' || maxHeight !== 'none' || ['hidden', 'clip'].includes(overflow);
      if (constrained) boundary = parent;
      else if (boundary) break;
    }
    if (boundary) return boundary;
    const parent = element.offsetParent;
    return parent && parent !== document.body && parent !== document.documentElement ? parent : element;
  }

  function ensureNode(record, loading = false) {
    if (!record.element.isConnected) return null;
    if (record.node?.isConnected) {
      if (loading || !record.node.__itInlineLoading) return record.node;
      record.node.remove();
      record.node = null;
    }
    record.node?.remove();
    if (loading && record.element.matches('p, h1, h2, h3, li, blockquote, a, .content')) {
      const node = document.createElement('span');
      node.lang = 'zh-CN';
      node.__itInlineLoading = true;
      record.node = node;
      record.anchor = record.element;
      record.element.append(node);
      showLoading(node);
      node.hidden = !enabled;
      return node;
    }
    record.anchor = translationAnchor(record.element);
    const inline = record.anchor === record.element && record.element.matches('a, button') &&
      getComputedStyle(record.element).display.startsWith('inline');
    const node = document.createElement(inline ? 'span' : 'div');
    node.className = loading ? 'it-loading' : 'it-translation';
    node.lang = 'zh-CN';
    node.style.cssText = loading
      ? 'color:#577187;font:13px/1.5 system-ui;margin:3px 0 8px;min-height:20px'
      : TRANSLATION_STYLE;
    alignTranslation(record, node);
    if (inline) node.style.cssText += ';margin:0 0 0 .3em;font-size:.9em';
    node.hidden = !enabled;
    node.__itAnchor = record.anchor;
    node.__itSource = record.element;
    let after = record.anchor;
    while (after.nextElementSibling?.__itAnchor === record.anchor &&
           (after.nextElementSibling.__itSource.compareDocumentPosition(record.element) & Node.DOCUMENT_POSITION_FOLLOWING)) {
      after = after.nextElementSibling;
    }
    after.insertAdjacentElement('afterend', node);
    record.node = node;
    return node;
  }

  function display(record, translation) {
    record.status = 'done';
    const node = ensureNode(record);
    if (!node) return;
    node.className = 'it-translation';
    node.onclick = null;
    node.lang = 'zh-CN';
    node.style.cssText = TRANSLATION_STYLE;
    alignTranslation(record, node);
    if (node.tagName === 'SPAN') node.style.cssText += ';margin:0 0 0 .3em;font-size:.9em';
    renderTranslation(record, node, translation);
    node.hidden = !enabled;
  }

  function register(element) {
    const text = eligible(element);
    const current = records.get(element);
    if (!text) {
      if (current) {
        current.node?.remove();
        observer.unobserve(element);
        visible.delete(element);
        records.delete(element);
      }
      return;
    }
    if (current && current.source === text) return;
    if (current) current.node?.remove();
    const record = { element, source: text, ...linkedInput(element, text), node: null, status: 'idle' };
    records.set(element, record);
    observer.observe(element);
    if (visible.has(element) || (enabled && isNearViewport(element))) {
      visible.add(element);
      schedulePump();
    }
  }

  function isNearViewport(element) {
    const rect = element.getBoundingClientRect();
    return rect.bottom > -450 && rect.top < innerHeight + 450 && rect.right > 0 && rect.left < innerWidth;
  }

  function scan(root) {
    if (!root || !root.isConnected) return;
    segmentInlineTextContainers(root);
    const area = sourceRoot();
    if (!area || (root !== document && root !== area && !area.contains(root) && !root.contains(area))) return;
    const scope = root === document || root.contains(area) ? area : root;
    if (scope.matches?.(SELECTOR)) register(scope);
    for (const element of scope.querySelectorAll(SELECTOR)) register(element);
  }

  function segmentInlineTextContainers(root) {
    const selector = '.box-content, .post-content, .forum-post, .forumPost';
    const containers = [];
    if (root.matches?.(selector)) containers.push(root);
    containers.push(...root.querySelectorAll?.(selector) || []);
    for (const container of containers) {
      if (container.dataset.itSegmented === 'true') continue;
      container.dataset.itSegmented = 'true';
      let group = [];
      const flush = () => {
        if (!group.some(node => node.textContent?.trim().length >= 8)) {
          group = [];
          return;
        }
        const segment = document.createElement('span');
        segment.dataset.itSourceSegment = 'true';
        group[0].parentNode.insertBefore(segment, group[0]);
        for (const node of group) segment.append(node);
        group = [];
      };
      for (const node of [...container.childNodes]) {
        const block = node.nodeType === Node.ELEMENT_NODE &&
          node.matches('h1, h2, h3, h4, p, div, section, article, table, hr, ul, ol, blockquote, form, pre, aside');
        if (block) flush();
        else group.push(node);
      }
      flush();
    }
  }

  const observer = new IntersectionObserver(entries => {
    if (!enabled) return;
    for (const entry of entries) {
      if (entry.isIntersecting) visible.add(entry.target);
      else visible.delete(entry.target);
    }
    schedulePump();
  }, { rootMargin: '450px 0px', threshold: 0 });

  const changes = new MutationObserver(mutations => {
    const roots = new Set();
    for (const mutation of mutations) {
      const parent = mutation.target.nodeType === Node.ELEMENT_NODE
        ? mutation.target : mutation.target.parentElement;
      if (parent?.closest?.('#it-root, .it-translation, .it-loading')) continue;
      if (mutation.type === 'characterData') {
        const block = parent?.closest?.(SELECTOR);
        if (block) roots.add(block);
      } else {
        for (const node of mutation.addedNodes) {
          if (node.nodeType === Node.ELEMENT_NODE && !node.matches('#it-root, .it-translation, .it-loading')) {
            if (node.matches(SELECTOR)) register(node);
            roots.add(node);
          }
        }
        if (parent?.matches?.(SELECTOR)) roots.add(parent);
      }
      if (parent?.matches?.(SELECTOR) && mutation.type === 'childList') register(parent);
    }
    if (!roots.size) return;
    clearTimeout(scanTimer);
    scanTimer = setTimeout(() => {
      for (const root of roots) scan(root);
      for (const [element, record] of records) {
        if (element.isConnected) continue;
        observer.unobserve(element);
        record.node?.remove();
        visible.delete(element);
        records.delete(element);
      }
    }, 90);
  });

  function schedulePump() {
    if (!enabled || inFlight >= MAX_CONCURRENT_BATCHES) return;
    if (!cacheReady) {
      cacheLoadPromise.then(() => { if (enabled) schedulePump(); });
      return;
    }
    clearTimeout(pumpTimer);
    pumpTimer = setTimeout(pump, PUMP_DELAY_MS);
  }

  async function sendBatch(texts) {
    let response = await send({ type: 'TRANSLATE', texts });
    if (response.error !== 'login_opened') return response;
    showTip('已打开 ChatGPT 授权页，完成后继续翻译。', 0);
    for (let index = 0; index < 300 && enabled; index++) {
      await new Promise(resolve => setTimeout(resolve, 2000));
      if (!enabled) return { error: 'cancelled' };
      const status = await send({ type: 'STATUS' });
      if (status.error) return status;
      if (status.signed_in) return send({ type: 'TRANSLATE', texts });
    }
    return { error: 'sign_in_required' };
  }

  async function pump() {
    if (!enabled || inFlight >= MAX_CONCURRENT_BATCHES) return;
    const pending = [...records.values()].filter(record =>
      (visible.has(record.element) || isNearViewport(record.element)) &&
      record.status === 'idle' && record.element.isConnected && !inFlightTexts.has(record.text));
    // Prioritize narrative text in the primary content column over sidebars,
    // metadata and standalone links; then prefer visible and nearby elements.
    const position = record => {
      const rect = record.element.getBoundingClientRect();
      const onScreen = rect.bottom > 0 && rect.top < innerHeight && rect.right > 0 && rect.left < innerWidth;
      const distance = onScreen ? 0 : Math.min(Math.abs(rect.top - innerHeight), Math.abs(rect.bottom));
      const element = record.element;
      const peripheral = element.closest('aside, [role="complementary"], .sidebar, #sidebar, .sideBar');
      const primary = !peripheral && element.closest(
        'main, article, [role="main"], #main, #content, .main-content, .mainContent, .newsList, .newsListItem, .article, .article-content, .articleContent, .box-content, .lbox, .newsPost, .forumPost, .forum-table-container');
      const prose = element.matches('p, blockquote, .content, .article-content, .articleContent');
      const heading = element.matches('h1, h2, h3');
      const narrative = prose || heading ||
        element.matches('.content, .newsListItem, .article, .article-content, .articleContent');
      const standalone = element.matches('a, button');
      // Keep the primary column in visual top-to-bottom order. A lower
      // paragraph must not jump ahead of the heading/content above it just
      // because it is prose; sidebars remain a later priority.
      const priority = peripheral ? 4 : primary ? 0 : narrative ? 1 : standalone ? 5 : 4;
      return { priority, onScreen, distance, top: rect.top };
    };
    const positions = new Map(pending.map(record => [record, position(record)]));
    pending.sort((a, b) => {
      const left = positions.get(a), right = positions.get(b);
      return left.priority - right.priority || Number(right.onScreen) - Number(left.onScreen) ||
        left.distance - right.distance || left.top - right.top;
    });
    const batch = [];
    let chars = 0;
    for (const record of pending) {
      if (cache.has(record.text)) {
        display(record, cache.get(record.text));
        continue;
      }
      if (batch.length >= MAX_BATCH_ITEMS || chars + record.text.length > 3000) break;
      record.status = 'working';
      const node = ensureNode(record, true);
      if (node) showLoading(node);
      batch.push(record);
      chars += record.text.length;
    }
    if (!batch.length) {
      textBatchCompleted = !hasVisibleTextPending();
      maybeStartImages();
      return;
    }
    inFlight++;
    button.dataset.loading = 'true';
    const requestGeneration = generation;
    const uniqueTexts = [...new Set(batch.map(record => record.text))];
    for (const text of uniqueTexts) inFlightTexts.add(text);
    schedulePump();
    const failBatch = error => {
      for (const record of batch) {
        if (records.get(record.element) !== record) continue;
        record.status = 'failed';
        if (record.node) {
          record.node.textContent = '翻译未完成，点击这里重试';
          record.node.onclick = () => { record.status = 'idle'; schedulePump(); };
          record.node.hidden = !enabled;
        }
      }
      if (enabled) showTip(error === 'service_offline' ? '本地服务未启动。' : '翻译失败，可点击段落重试。');
    };
    try {
      const result = await sendBatch(uniqueTexts);
      if (requestGeneration !== generation) return;
      if (!Array.isArray(result.translations) || result.translations.length !== uniqueTexts.length ||
          result.translations.some(text => typeof text !== 'string' || !text.trim())) {
        failBatch(result.error);
        return;
      }
      const translated = new Map(uniqueTexts.map((text, index) => [text, result.translations[index]]));
      batch.forEach(record => {
        const translation = translated.get(record.text);
        if (cache.size > 500) cache.delete(cache.keys().next().value);
        cache.set(record.text, translation);
        persistTranslation(record.text, translation);
        if (records.get(record.element) === record) display(record, translation);
      });
      tip.hidden = true;
    } catch (_) {
      if (requestGeneration === generation) failBatch('translation_failed');
    } finally {
      for (const text of uniqueTexts) inFlightTexts.delete(text);
      inFlight--;
      if (!inFlight) delete button.dataset.loading;
      textBatchCompleted = true;
      maybeStartImages();
      schedulePump();
    }
  }

  function setEnabled(next) {
    if (enabled === next) return;
    enabled = next;
    button.textContent = next ? '原' : '译';
    button.setAttribute('aria-pressed', String(next));
    button.setAttribute('aria-label', next ? '显示原文' : '开启双语翻译');
    for (const record of records.values()) {
      if (record.node) record.node.hidden = !next;
    }
    if (next) {
      textBatchCompleted = false;
      scan(document);
      for (const element of records.keys()) {
        if (element.isConnected) observer.observe(element);
      }
      changes.observe(document.body, { subtree: true, childList: true, characterData: true });
      showTip('双语已开启，滚动时自动翻译。', 1800);
      schedulePump();
    } else {
      textBatchCompleted = false;
      visibleImages?.disable();
      generation++;
      observer.disconnect();
      changes.disconnect();
      clearTimeout(pumpTimer);
      visible.clear();
      tip.hidden = true;
      for (const record of records.values()) {
        if (record.status !== 'working') continue;
        record.status = 'idle';
        record.node?.remove();
        record.node = null;
      }
    }
  }

  function toggle() {
    if (Date.now() - lastToggle < 250) return;
    lastToggle = Date.now();
    setEnabled(!enabled);
    syncImages();
  }

  function setScope(next, persist = false) {
    if (persist) {
      userChangedScope = true;
      chrome.storage.local.set({ [siteScopeKey]: next });
    }
    if (!['smart', 'all'].includes(next) || next === pageScope) return;
    pageScope = next;
    cache.clear();
    refreshTranslationCache();
    generation++;
    observer.disconnect();
    visible.clear();
    for (const record of records.values()) record.node?.remove();
    records.clear();
    if (enabled) {
      scan(document);
      schedulePump();
    }
    showTip(next === 'all' ? '已切换到全区域翻译。' : '已切换到智能翻译。', 1800);
  }

  button.addEventListener('click', toggle);
  document.addEventListener('keydown', event => {
    if (event.repeat || event.isComposing || event.defaultPrevented || event.metaKey || event.shiftKey) return;
    const focused = document.activeElement;
    if (focused?.matches?.('input, textarea, select') || focused?.isContentEditable) return;
    const altA = event.altKey && !event.ctrlKey && event.key.toLowerCase() === 'a';
    const altW = event.altKey && !event.ctrlKey && event.key.toLowerCase() === 'w';
    const ctrlA = ctrlAEnabled && event.ctrlKey && !event.altKey && event.key.toLowerCase() === 'a'
      && !window.getSelection()?.toString();
    if (!altA && !ctrlA && !altW) return;
    event.preventDefault();
    event.stopPropagation();
    if (altW) {
      setScope(pageScope === 'all' ? 'smart' : 'all', true);
      if (!enabled) {
        setEnabled(true);
        syncImages();
      }
    } else toggle();
  }, true);

  function pageContext() {
    const root = document.querySelector('article, main, [role="main"], #main, #content, .main-content, .mainContent') || document.body;
    const clone = root.cloneNode(true);
    clone.querySelectorAll('script, style, noscript, iframe, canvas, form, input, textarea, select, #it-root, .it-translation, .it-loading').forEach(node => node.remove());
    const content = clone.textContent.replace(/\s+/g, ' ').trim().slice(0, 20000);
    const headings = [...root.querySelectorAll('h1, h2, h3')].map(node => node.textContent.replace(/\s+/g, ' ').trim())
      .filter(Boolean).slice(0, 30);
    const links = [...root.querySelectorAll('a[href]')].map(node => ({
      text: node.textContent.replace(/\s+/g, ' ').trim().slice(0, 160),
      href: node.href,
      context: (node.closest('li, article, [data-sokoban-container], [data-hveid]')?.textContent ||
        node.parentElement?.textContent || node.textContent).replace(/\s+/g, ' ').trim().slice(0, 500),
    })).filter(link => link.text && /^https?:/.test(link.href)).slice(0, 40);
    return {
      title: document.title.slice(0, 500),
      url: location.href.slice(0, 2048),
      description: document.querySelector('meta[name="description"]')?.content?.slice(0, 1000) || '',
      language: document.documentElement.lang || '',
      headings,
      links,
      selection: window.getSelection()?.toString().trim().slice(0, 5000) || '',
      content,
    };
  }

  function normalizedAssistantText(value) {
    return String(value || '').replace(/\s+/g, ' ').trim();
  }

  function highlightAssistantQuote(quote) {
    const wanted = normalizedAssistantText(quote);
    if (!wanted) return false;
    document.querySelectorAll('.it-assistant-highlight').forEach(node => node.classList.remove('it-assistant-highlight'));
    const candidates = [...document.querySelectorAll('article, main, [role="main"], #main, #content, p, h1, h2, h3, li, blockquote, td, dd, dt')]
      .filter(node => !node.closest('#it-root') && !node.closest('[aria-hidden="true"]'))
      .map(node => ({ node, text: normalizedAssistantText(node.textContent) }))
      .filter(item => item.text.includes(wanted))
      .sort((left, right) => left.text.length - right.text.length);
    const target = candidates[0]?.node;
    if (!target) return false;
    target.classList.add('it-assistant-highlight');
    const highlighted = target.classList.contains('it-assistant-highlight');
    try {
      target.scrollIntoView({ behavior: 'smooth', block: 'center', inline: 'nearest' });
    } catch (_) {
      target.scrollIntoView();
    }
    clearTimeout(assistantHighlightTimer);
    assistantHighlightTimer = setTimeout(() => target.classList.remove('it-assistant-highlight'), 8000);
    return highlighted;
  }

  chrome.runtime.onMessage.addListener((message, _sender, reply) => {
    if (message?.type === 'PAGE_TOGGLE') {
      toggle();
      reply({ enabled, scope: pageScope });
    } else if (message?.type === 'PAGE_STATE') {
      reply({ enabled, scope: pageScope });
    } else if (message?.type === 'PAGE_SCOPE') {
      if (['smart', 'all'].includes(message.scope)) setScope(message.scope, true);
      reply({ enabled, scope: pageScope });
    } else if (message?.type === 'PAGE_CONTEXT') {
      reply({ page: pageContext() });
    } else if (message?.type === 'GET_SELECTION') {
      reply({ text: window.getSelection()?.toString().trim().slice(0, 5000) || '' });
    } else if (message?.type === 'HIGHLIGHT_QUOTE') {
      reply({ highlighted: highlightAssistantQuote(message.quote) });
    } else if (message?.type === 'IMAGE_PANEL') {
      imagePanel.hidden = false;
      imageBody.replaceChildren();
      if (message.status === 'done' && Array.isArray(message.lines)) {
        if (!message.lines.length) imageBody.textContent = '未识别到文字。';
        for (const line of message.lines) {
          const original = document.createElement('p');
          original.textContent = line.text;
          const translation = document.createElement('strong');
          translation.textContent = line.translation;
          imageBody.append(original, translation);
        }
      } else if (message.status === 'loading') {
        imageBody.textContent = '正在识别图片文字并翻译…';
      } else {
        imageBody.textContent = message.error === 'ocr_unavailable'
          ? '无法识别图片，请确认 Windows 已安装对应 OCR 语言。'
          : '图片翻译失败；可能图片不允许匿名读取、格式不支持或本地服务未启动。';
      }
      reply({ shown: true });
    }
  });
  cacheLoadPromise = chrome.storage.local.get([
    'ctrlAEnabled', siteScopeKey, 'imageAutoEnabled', 'model', 'modelExplicit',
  ]).then(async settings => {
    ctrlAEnabled = settings.ctrlAEnabled !== false;
    autoImageEnabled = settings.imageAutoEnabled !== false;
    if (!userChangedScope && ['smart', 'all'].includes(settings[siteScopeKey])) pageScope = settings[siteScopeKey];
    cacheModel = selectedModel(settings);
    await hydrateTranslationCache();
    syncImages();
  }).catch(() => {
    cacheReady = true;
  });
  chrome.storage.onChanged.addListener((updates, area) => {
    if (area !== 'local') return;
    if (updates.ctrlAEnabled) ctrlAEnabled = updates.ctrlAEnabled.newValue !== false;
    if (updates[siteScopeKey]) setScope(updates[siteScopeKey].newValue);
    if (updates.imageAutoEnabled) {
      autoImageEnabled = updates.imageAutoEnabled.newValue !== false;
      syncImages();
    }
    if ((updates.model && updates.model.oldValue !== updates.model.newValue)
        || (updates.modelExplicit && updates.modelExplicit.oldValue !== updates.modelExplicit.newValue)) {
      generation++;
      cache.clear();
      cacheReady = false;
      cacheLoadPromise = chrome.storage.local.get(['model', 'modelExplicit']).then(async settings => {
        cacheModel = selectedModel(settings);
        await hydrateTranslationCache();
      }).catch(() => { cacheReady = true; });
      visibleImages?.disable();
      syncImages();
      for (const record of records.values()) {
        record.node?.remove();
        record.node = null;
        record.status = 'idle';
      }
      if (enabled) {
        observer.disconnect();
        visible.clear();
        for (const element of records.keys()) {
          if (element.isConnected) observer.observe(element);
        }
      }
      schedulePump();
    }
  });
  window.__itBilingualController = { toggle, ensureHost };
})();
