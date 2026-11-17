const understandNode = document.getElementById('understand');
const researchNode = document.getElementById('research');
const reviewNode = document.getElementById('review');
const compareNode = document.getElementById('compare');
const refreshNode = document.getElementById('refresh');
const statusNode = document.getElementById('status');
const resultNode = document.getElementById('result');
const titleNode = document.getElementById('page-title');
const urlNode = document.getElementById('page-url');
let currentReview = null;

const send = message => new Promise(resolve => {
  chrome.runtime.sendMessage(message, answer => {
    resolve(chrome.runtime.lastError ? { error: 'service_offline' } : (answer || { error: 'service_offline' }));
  });
});

async function activeTab() {
  const [tab] = await chrome.tabs.query({ active: true, lastFocusedWindow: true });
  return tab;
}

function isSearchPage(url) {
  try {
    const page = new URL(url);
    const host = page.hostname.toLowerCase();
    const knownEngine = host === 'google.com' || host.endsWith('.google.com') ||
      host === 'bing.com' || host.endsWith('.bing.com') ||
      host === 'duckduckgo.com' || host.endsWith('.duckduckgo.com');
    const fixtureSearch = host === '127.0.0.1' && page.pathname === '/search';
    return (knownEngine || fixtureSearch) && page.searchParams.has('q');
  } catch (_) {
    return false;
  }
}

function setPage(tab) {
  titleNode.textContent = tab?.title || '当前页面';
  urlNode.textContent = tab?.url || '';
  urlNode.href = /^https?:\/\//.test(tab?.url || '') ? tab.url : '#';
  reviewNode.disabled = !isSearchPage(tab?.url || '');
}

function fillList(id, values) {
  const node = document.getElementById(id);
  node.replaceChildren();
  for (const value of values || []) {
    const item = document.createElement('li');
    item.textContent = value;
    node.append(item);
  }
  return Boolean(values?.length);
}

function render(result) {
  document.getElementById('summary').textContent = result.summary || '';
  const points = document.getElementById('points');
  points.replaceChildren();
  for (const point of result.key_points || []) {
    const item = document.createElement('div');
    item.className = 'item';
    const text = document.createElement('strong');
    text.textContent = point.text;
    item.append(text);
    if (point.quote) {
      const quote = document.createElement('blockquote');
      quote.textContent = point.quote;
      item.append(quote);
    }
    points.append(item);
  }
  document.getElementById('points-block').hidden = !(result.key_points?.length);
  const terms = document.getElementById('terms');
  terms.replaceChildren();
  for (const term of result.terms || []) {
    const item = document.createElement('div');
    item.className = 'item';
    const name = document.createElement('strong');
    name.textContent = term.term;
    const explanation = document.createElement('span');
    explanation.textContent = term.explanation;
    item.append(name, explanation);
    terms.append(item);
  }
  document.getElementById('terms-block').hidden = !(result.terms?.length);
  document.getElementById('actions-block').hidden = !fillList('actions', result.actions);
  document.getElementById('caveats-block').hidden = !fillList('caveats', result.caveats);
  document.getElementById('research-block').hidden = true;
  document.getElementById('queries').replaceChildren();
  document.getElementById('review-block').hidden = true;
  document.getElementById('sources').replaceChildren();
  document.getElementById('comparison-block').hidden = true;
  document.getElementById('comparison-notes').replaceChildren();
  document.getElementById('compare').disabled = true;
  researchNode.disabled = false;
  resultNode.hidden = false;
}

function renderResearch(plan) {
  document.getElementById('research-intent').textContent = plan.intent || '';
  const queries = document.getElementById('queries');
  queries.replaceChildren();
  for (const item of plan.queries || []) {
    const card = document.createElement('div');
    card.className = 'query';
    const query = document.createElement('p');
    query.className = 'query-text';
    query.textContent = item.query;
    const purpose = document.createElement('p');
    purpose.className = 'query-purpose';
    purpose.textContent = item.purpose;
    const open = document.createElement('button');
    open.className = 'search-link';
    open.type = 'button';
    open.textContent = '在新标签搜索';
    open.addEventListener('click', () => {
      chrome.tabs.create({ url: `https://www.google.com/search?q=${encodeURIComponent(item.query)}` });
    });
    card.append(query, purpose, open);
    queries.append(card);
  }
  document.getElementById('checks-block').hidden = !fillList('checks', plan.checks);
  document.getElementById('research-block').hidden = false;
}

function renderReview(review) {
  currentReview = review;
  document.getElementById('review-overall').textContent = review.overall || '';
  const links = Array.isArray(review.links) ? review.links : [];
  const sources = document.getElementById('sources');
  sources.replaceChildren();
  for (const item of review.sources || []) {
    const link = links[item.link_index];
    if (!link || !/^https?:\/\//.test(link.href || '')) continue;
    const card = document.createElement('div');
    card.className = 'source-card';
    const title = document.createElement('a');
    title.href = link.href;
    title.target = '_blank';
    title.rel = 'noopener noreferrer';
    title.textContent = link.text || link.href;
    const select = document.createElement('input');
    select.type = 'checkbox';
    select.className = 'source-check';
    select.dataset.index = String(item.link_index);
    select.addEventListener('change', updateCompareButton);
    const selectWrap = document.createElement('div');
    selectWrap.className = 'source-select';
    selectWrap.append(select, title);
    const reason = document.createElement('p');
    reason.innerHTML = '<span class="source-label">为什么：</span>';
    reason.append(document.createTextNode(item.reason));
    const fit = document.createElement('p');
    fit.innerHTML = '<span class="source-label">适合解决：</span>';
    fit.append(document.createTextNode(item.fit));
    const evidence = document.createElement('p');
    evidence.innerHTML = '<span class="source-label">页面证据：</span>';
    evidence.append(document.createTextNode(item.evidence));
    const caveat = document.createElement('p');
    caveat.innerHTML = '<span class="source-label">限制：</span>';
    caveat.append(document.createTextNode(item.caveat || '未提供'));
    card.append(selectWrap, reason, fit, evidence, caveat);
    sources.append(card);
  }
  updateCompareButton();
  document.getElementById('review-block').hidden = !sources.children.length;
}

function updateCompareButton() {
  const count = document.querySelectorAll('.source-check:checked').length;
  document.getElementById('compare').disabled = count < 2 || count > 3;
}

function renderComparison(comparison) {
  document.getElementById('comparison-summary').textContent = comparison.summary || '';
  document.getElementById('comparison-agreements-block').hidden =
    !fillList('comparison-agreements', comparison.agreements);
  document.getElementById('comparison-differences-block').hidden =
    !fillList('comparison-differences', comparison.differences);
  document.getElementById('comparison-gaps-block').hidden =
    !fillList('comparison-gaps', comparison.gaps);
  const notes = document.getElementById('comparison-notes');
  notes.replaceChildren();
  const sources = comparison.sources || [];
  for (const item of comparison.source_notes || []) {
    const source = sources[item.source_index];
    if (!source) continue;
    const note = document.createElement('div');
    note.className = 'comparison-note';
    const link = document.createElement('a');
    link.href = source.url;
    link.target = '_blank';
    link.rel = 'noopener noreferrer';
    link.textContent = source.title || source.url;
    const text = document.createElement('p');
    text.textContent = `${item.note}${item.caveat ? `（限制：${item.caveat}）` : ''}`;
    note.append(link, text);
    notes.append(note);
  }
  document.getElementById('comparison-block').hidden = false;
}

async function understand() {
  understandNode.disabled = true;
  researchNode.disabled = true;
  refreshNode.disabled = true;
  resultNode.hidden = true;
  statusNode.textContent = '正在读取当前页面并整理…';
  try {
    const tab = await activeTab();
    setPage(tab);
    if (!tab?.id && !/^https?:\/\//.test(tab?.url || '')) {
      statusNode.textContent = '找不到当前网页标签。';
    }
    const response = await send({
      type: 'UNDERSTAND_PAGE',
      tabId: /^https?:\/\//.test(tab?.url || '') ? tab.id : undefined,
    });
    if (response.error) {
      statusNode.textContent = response.error === 'login_opened'
        ? '已打开 ChatGPT 授权页，完成后再点击“了解此页”。'
        : `无法了解此页：${response.error}`;
      return;
    }
    render(response);
    statusNode.textContent = '已完成；回答仅基于本次读取的当前页面。';
  } catch (error) {
    statusNode.textContent = `读取失败：${error.message || '未知错误'}`;
  } finally {
    understandNode.disabled = false;
    refreshNode.disabled = false;
  }
}

async function research() {
  researchNode.disabled = true;
  understandNode.disabled = true;
  refreshNode.disabled = true;
  statusNode.textContent = '正在根据当前页面整理检索方向…';
  try {
    const tab = await activeTab();
    setPage(tab);
    const response = await send({
      type: 'RESEARCH_PAGE',
      tabId: /^https?:\/\//.test(tab?.url || '') ? tab.id : undefined,
    });
    if (response.error) {
      statusNode.textContent = response.error === 'login_opened'
        ? '已打开 ChatGPT 授权页，完成后再点击“找更好的来源”。'
        : `无法生成研究方向：${response.error}`;
      return;
    }
    renderResearch(response);
    statusNode.textContent = '已生成检索方向；搜索结果会在新标签页打开。';
  } catch (error) {
    statusNode.textContent = `研究失败：${error.message || '未知错误'}`;
  } finally {
    understandNode.disabled = false;
    researchNode.disabled = false;
    refreshNode.disabled = false;
  }
}

async function review() {
  reviewNode.disabled = true;
  understandNode.disabled = true;
  researchNode.disabled = true;
  refreshNode.disabled = true;
  statusNode.textContent = '正在从当前搜索页筛选候选来源…';
  try {
    const tab = await activeTab();
    setPage(tab);
    if (!isSearchPage(tab?.url || '')) {
      statusNode.textContent = '请先打开搜索结果页，再分析候选来源。';
      return;
    }
    const response = await send({
      type: 'REVIEW_SEARCH_RESULTS',
      tabId: tab.id,
    });
    if (response.error) {
      statusNode.textContent = response.error === 'login_opened'
        ? '已打开 ChatGPT 授权页，完成后再点击“分析当前搜索结果”。'
        : `无法分析搜索结果：${response.error}`;
      return;
    }
    renderReview(response);
    statusNode.textContent = '已完成；候选链接来自搜索页，URL 未由模型生成。';
  } catch (error) {
    statusNode.textContent = `分析失败：${error.message || '未知错误'}`;
  } finally {
    understandNode.disabled = false;
    researchNode.disabled = false;
    refreshNode.disabled = false;
    setPage(await activeTab());
  }
}

async function compareSources() {
  const selected = [...document.querySelectorAll('.source-check:checked')]
    .map(node => currentReview?.links?.[Number(node.dataset.index)])
    .filter(link => link && /^https?:\/\//.test(link.href || ''));
  if (selected.length < 2 || selected.length > 3) return;
  compareNode.disabled = true;
  understandNode.disabled = true;
  researchNode.disabled = true;
  reviewNode.disabled = true;
  refreshNode.disabled = true;
  statusNode.textContent = '正在打开候选来源并读取正文（完成后会关闭临时标签）…';
  try {
    const response = await send({
      type: 'COMPARE_SOURCES',
      sources: selected.map(link => ({ text: link.text, href: link.href })),
    });
    if (response.error) {
      statusNode.textContent = response.error === 'login_opened'
        ? '已打开 ChatGPT 授权页，完成后再点击“对比选中来源”。'
        : `无法对比来源：${response.error}`;
      return;
    }
    renderComparison(response);
    statusNode.textContent = '已完成；临时来源标签已关闭，结果仅基于本次读取内容。';
  } catch (error) {
    statusNode.textContent = `对比失败：${error.message || '未知错误'}`;
  } finally {
    understandNode.disabled = false;
    researchNode.disabled = false;
    reviewNode.disabled = false;
    refreshNode.disabled = false;
    updateCompareButton();
  }
}

async function refresh() {
  setPage(await activeTab());
}

understandNode.addEventListener('click', understand);
researchNode.addEventListener('click', research);
reviewNode.addEventListener('click', review);
compareNode.addEventListener('click', compareSources);
refreshNode.addEventListener('click', refresh);
chrome.tabs.onActivated.addListener(refresh);
chrome.tabs.onUpdated.addListener((_tabId, changeInfo) => {
  if (changeInfo.status === 'complete') refresh();
});
refresh();
