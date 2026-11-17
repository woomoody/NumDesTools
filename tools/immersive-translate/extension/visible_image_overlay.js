// Visible-image translation overlay, isolated from page JavaScript.
(() => {
  'use strict';
  if (globalThis.createVisibleImageOverlay) return;

  globalThis.createVisibleImageOverlay = ({ translate, maxImages = 4, getCached, setCached } = {}) => {
    if (typeof translate !== 'function') throw new TypeError('translate callback required');
    const limit = Math.max(1, Math.min(4, Number.isFinite(maxImages) ? Math.floor(maxImages) : 4));
    let enabled = false, generation = 0, requested = 0, busy = false, frame = 0, host, root, observer;
    const entries = new Map(), cache = new Map(), attempted = new Set();

    const validUrl = image => {
      try {
        const url = new URL(image.currentSrc || image.src, document.baseURI);
        // Never automatically forward signed/query URLs, URL credentials, blobs, or inline content.
        return /^https?:$/.test(url.protocol) && !url.username && !url.password && !url.search && !url.hash ? url.href : null;
      } catch (_) { return null; }
    };
    const visible = image => {
      if (!image.isConnected || !image.complete || !image.naturalWidth || !validUrl(image)) return false;
      const style = getComputedStyle(image), r = image.getBoundingClientRect();
      return style.visibility === 'visible' && style.display !== 'none' && Number(style.opacity) !== 0 &&
        style.transform === 'none' && ['fill', 'contain'].includes(style.objectFit) &&
        (style.objectFit !== 'contain' || style.objectPosition === '50% 50%') &&
        r.width >= 240 && r.height >= 70 && r.right > 0 && r.bottom > 0 && r.left < innerWidth && r.top < innerHeight;
    };
    const validResult = result => result && Number.isFinite(result.width) && result.width > 0 &&
      Number.isFinite(result.height) && result.height > 0 && Array.isArray(result.lines) && result.lines.length <= 256;
    const showFallback = (image, entry) => {
      entry.node.hidden = true;
      if (entry.fallback?.isConnected) return;
      let anchor = image.closest('a, picture') || image;
      let bounded = null;
      for (let parent = anchor.parentElement, depth = 0;
           parent && parent !== document.body && parent !== document.documentElement && depth < 8;
           parent = parent.parentElement, depth++) {
        const height = String(parent.computedStyleMap?.().get('height') || 'auto');
        const maxHeight = String(parent.computedStyleMap?.().get('max-height') || 'none');
        const overflow = getComputedStyle(parent).overflowY;
        if (height !== 'auto' || maxHeight !== 'none' || ['hidden', 'clip'].includes(overflow)) bounded = parent;
        else if (bounded) break;
      }
      if (bounded) anchor = bounded;
      const fallback = document.createElement('div');
      fallback.setAttribute('data-it-image-fallback', '');
      fallback.style.cssText = 'display:block;box-sizing:border-box;margin:4px 0 8px;padding:5px 8px;' +
        'background:#202020;color:#fff;font:14px/1.4 system-ui,sans-serif;white-space:normal';
      const shadow = fallback.attachShadow({mode:'open'});
      for (const line of entry.node.children) {
        const text = document.createElement('div');
        text.textContent = line.textContent;
        shadow.append(text);
      }
      anchor.insertAdjacentElement('afterend', fallback);
      entry.fallback = fallback;
    };
    const draw = () => {
      frame = 0;
      if (!enabled) return;
      for (const [image, entry] of entries) {
        const r = image.getBoundingClientRect();
        if (!entry.node.isConnected) continue;
        if (!visible(image) || validUrl(image) !== entry.url) { entry.node.hidden = true; continue; }
        const style = getComputedStyle(image);
        // Complex cropping/transforms make pixel alignment ambiguous; fail closed.
        if (style.transform !== 'none' || !['fill', 'contain'].includes(style.objectFit) ||
            (style.objectFit === 'contain' && style.objectPosition !== '50% 50%')) { entry.node.hidden = true; continue; }
        const result = entry.result;
        let left = r.left, top = r.top, width = r.width, height = r.height;
        if (style.objectFit === 'contain') {
          const scale = Math.min(width / result.width, height / result.height);
          const w = result.width * scale, h = result.height * scale;
          left += (width - w) / 2; top += (height - h) / 2; width = w; height = h;
        }
        const visibleLeft = Math.max(0, left), visibleRight = Math.min(innerWidth, left + width);
        const panelWidth = Math.min(240, width * .3, Math.max(0, visibleRight - visibleLeft - 8));
        const visibleTop = Math.max(0, top), visibleBottom = Math.min(innerHeight, top + height);
        const availableHeight = Math.max(0, visibleBottom - visibleTop - 8);
        Object.assign(entry.node.style, {width: `${panelWidth}px`, maxHeight: `${availableHeight}px`});
        entry.node.hidden = false;
        const panelHeight = entry.node.getBoundingClientRect().height;
        const validBounds = result.lines.every(({bounds:b}) => b &&
          [b.x, b.y, b.width, b.height].every(Number.isFinite) && b.x >= 0 && b.y >= 0 &&
          b.width > 0 && b.height > 0 && b.x + b.width <= result.width && b.y + b.height <= result.height);
        const boxes = validBounds ? result.lines.map(({bounds:b}) => ({
          left: left + b.x * width / result.width, top: top + b.y * height / result.height,
          right: left + (b.x + b.width) * width / result.width,
          bottom: top + (b.y + b.height) * height / result.height,
        })) : [];
        const xs = [visibleRight - panelWidth - 4, visibleLeft + 4];
        const ys = [visibleTop + 4, visibleBottom - panelHeight - 4];
        // Bound candidate positions even when OCR returns hundreds of lines;
        // every candidate is still checked against every recognized box.
        for (const box of boxes.slice(0, 12)) {
          xs.push(box.left - panelWidth - 4, box.right + 4);
          ys.push(box.top - panelHeight - 4, box.bottom + 4);
        }
        let point = null;
        if (validBounds && panelWidth >= 60 && panelHeight > 0 && entry.node.scrollHeight <= availableHeight + 1) {
          for (const y of ys) {
            for (const x of xs) {
              if (x < visibleLeft || x + panelWidth > visibleRight || y < visibleTop || y + panelHeight > visibleBottom) continue;
              if (boxes.some(box => x < box.right + 2 && x + panelWidth > box.left - 2 &&
                  y < box.bottom + 2 && y + panelHeight > box.top - 2)) continue;
              point = {x, y};
              break;
            }
            if (point) break;
          }
        }
        if (!point) { showFallback(image, entry); continue; }
        entry.fallback?.remove();
        entry.fallback = null;
        Object.assign(entry.node.style, {left: `${point.x}px`, top: `${point.y}px`});
      }
    };
    const schedule = () => { if (enabled && !frame) frame = requestAnimationFrame(draw); };
    const scan = () => {
      if (!enabled) return;
      schedule();
      for (const [image, entry] of entries) {
        if (!image.isConnected || (image.complete && validUrl(image) !== entry.url)) {
          entry.node.remove(); entry.fallback?.remove(); entries.delete(image);
        }
      }
      if (busy) return;
      for (const image of document.images) {
        if (entries.has(image) || !visible(image)) continue;
        const url = validUrl(image);
        if (cache.has(url)) { render(image, url, cache.get(url)); continue; }
        const persisted = typeof getCached === 'function' ? getCached(url) : null;
        if (persisted) { cache.set(url, persisted); render(image, url, persisted); continue; }
        if (requested >= limit || attempted.has(url)) continue;
        busy = true; requested++; attempted.add(url);
        const token = generation;
        Promise.resolve().then(() => translate(url)).then(result => {
          if (!enabled || token !== generation || !image.isConnected || validUrl(image) !== url || !validResult(result)) return;
          cache.set(url, result); setCached?.(url, result); render(image, url, result);
        }).catch(() => {}).finally(() => {
          if (token !== generation) return;
          busy = false; scan();
        });
        break;
      }
    };
    const render = (image, url, result) => {
      if (!validResult(result)) return;
      const translations = result.lines
        .filter(line => typeof line.translation === 'string' && line.translation.trim() &&
          (!line.text || line.translation.trim() !== line.text.trim()))
        .map(line => line.translation.trim()).slice(0, 12);
      if (!translations.length) { entries.set(image, {url, result, node: document.createElement('div')}); return; }
      const panel = document.createElement('div'); panel.className = 'panel';
      for (const text of translations) { const line = document.createElement('div'); line.textContent = text.slice(0, 300); panel.append(line); }
      root.append(panel); entries.set(image, {url, result, node: panel}); schedule();
    };
    const enable = () => {
      if (enabled) return;
      enabled = true; generation++; requested = 0; busy = false;
      host = document.createElement('div'); host.setAttribute('data-it-image-overlay', '');
      Object.assign(host.style, {all:'initial', position:'fixed', inset:'0', zIndex:'2147483645', pointerEvents:'none'});
      root = host.attachShadow({mode:'open'});
      const css = document.createElement('style'); css.textContent = ':host{pointer-events:none}.panel{position:fixed;box-sizing:border-box;overflow:hidden;padding:6px 8px;border-radius:5px;background:rgba(12,12,12,.82);color:#fff;font:600 15px/1.35 system-ui,sans-serif;text-align:center;text-shadow:0 1px 2px #000;pointer-events:none}.panel[hidden]{display:none}'; root.append(css);
      (document.body || document.documentElement).append(host);
      window.addEventListener('scroll', scan, true); window.addEventListener('resize', scan);
      document.addEventListener('load', scan, true);
      observer = new MutationObserver(records => { if (records.some(r => !host.contains(r.target))) scan(); });
      observer.observe(document.documentElement, {subtree:true, childList:true, attributes:true, attributeFilter:['src','srcset','style','class']});
      scan();
    };
    const disable = () => {
      if (!enabled) return;
      enabled = false; generation++; observer.disconnect();
      window.removeEventListener('scroll', scan, true); window.removeEventListener('resize', scan);
      document.removeEventListener('load', scan, true);
      if (frame) cancelAnimationFrame(frame); frame = 0;
      host.remove();
      for (const entry of entries.values()) entry.fallback?.remove();
      entries.clear(); cache.clear(); attempted.clear();
    };
    return { enable, disable, refresh: scan };
  };
})();
