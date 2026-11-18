const understandNode = document.getElementById('understand');
const researchNode = document.getElementById('research');
const reviewNode = document.getElementById('review');
const compareNode = document.getElementById('compare');
const compareTabsNode = document.getElementById('compare-tabs');
const tabPickerNode = document.getElementById('tab-picker');
const tabListNode = document.getElementById('tab-list');
const compareSelectedTabsNode = document.getElementById('compare-selected-tabs');
const memoryNode = document.getElementById('memory');
const memoryPanelNode = document.getElementById('memory-panel');
const memorySearchNode = document.getElementById('memory-search');
const memoryStatusNode = document.getElementById('memory-status');
const memoryListNode = document.getElementById('memory-list');
const clearMemoryNode = document.getElementById('clear-memory');
const savePageNode = document.getElementById('save-page');
const saveSelectionNode = document.getElementById('save-selection');
const copySummaryNode = document.getElementById('copy-summary');
const findKeywordNode = document.getElementById('find-keyword');
const findKeywordButton = document.getElementById('find-keyword-button');
const imageUnderstandingNode = document.getElementById('image-understanding');
const imageUnderstandingMetaNode = document.getElementById('image-understanding-meta');
const understandImageNode = document.getElementById('understand-image');
const imageUnderstandingResultNode = document.getElementById('image-understanding-result');
const interactionNode = document.getElementById('interaction');
const questionNode = document.getElementById('question');
const askNode = document.getElementById('ask');
const explainSelectionNode = document.getElementById('explain-selection');
const simplifySelectionNode = document.getElementById('simplify-selection');
const selectionStatusNode = document.getElementById('selection-status');
const conversationNode = document.getElementById('conversation');
const refreshNode = document.getElementById('refresh');
const statusNode = document.getElementById('status');
const resultNode = document.getElementById('result');
const titleNode = document.getElementById('page-title');
const urlNode = document.getElementById('page-url');
let currentReview = null;
let currentPage = null;
let currentTabId = null;
let conversation = [];
let availableTabs = [];
let currentUnderstanding = null;
const MEMORY_KEY = 'itAssistantMemory';
const IMAGE_ASSISTANT_CONTEXT_KEY = 'itAssistantImageContext';
let pendingImageContext = null;

const send = message => new Promise(resolve => {
  chrome.runtime.sendMessage(message, answer => {
    resolve(chrome.runtime.lastError ? { error: 'service_offline' } : (answer || { error: 'service_offline' }));
  });
});

async function activeTab() {
  const activeTabs = await chrome.tabs.query({ active: true, lastFocusedWindow: true });
  let tab = activeTabs.find(candidate => /^https?:\/\//.test(candidate.url || ''));
  if (!tab) {
    const tabs = await chrome.tabs.query({ windowType: 'normal' });
    tab = tabs.find(candidate => candidate.active && /^https?:\/\//.test(candidate.url || '')) ||
      tabs.find(candidate => /^https?:\/\//.test(candidate.url || ''));
  }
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
  if (currentTabId !== null && currentTabId !== (tab?.id ?? null)) resetPageSession();
  currentTabId = tab?.id ?? null;
  titleNode.textContent = tab?.title || '当前页面';
  urlNode.textContent = tab?.url || '';
  urlNode.href = /^https?:\/\//.test(tab?.url || '') ? tab.url : '#';
  reviewNode.disabled = !isSearchPage(tab?.url || '');
}

function resetPageSession() {
  currentPage = null;
  currentUnderstanding = null;
  currentReview = null;
  conversation = [];
  conversationNode.replaceChildren();
  interactionNode.hidden = true;
  tabPickerNode.hidden = true;
  tabListNode.replaceChildren();
  compareSelectedTabsNode.disabled = true;
  setInteractionEnabled(false);
}

function setInteractionEnabled(enabled) {
  interactionNode.hidden = !enabled;
  askNode.disabled = !enabled;
  explainSelectionNode.disabled = !enabled;
  simplifySelectionNode.disabled = !enabled;
  savePageNode.disabled = !enabled;
  saveSelectionNode.disabled = !enabled;
  findKeywordNode.disabled = !enabled;
  findKeywordButton.disabled = !enabled;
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

async function copyText(value) {
  if (!value) return;
  try {
    await navigator.clipboard.writeText(value);
  } catch (_) {
    const input = document.createElement('textarea');
    input.value = value;
    document.body.append(input);
    input.select();
    document.execCommand('copy');
    input.remove();
  }
  statusNode.textContent = '已复制到剪贴板。';
}

function updateSelectedTabsButton() {
  const count = document.querySelectorAll('.tab-check:checked').length;
  compareSelectedTabsNode.disabled = count < 2 || count > 5;
}

function renderTabPicker() {
  tabListNode.replaceChildren();
  for (const tab of availableTabs) {
    const row = document.createElement('div');
    row.className = 'tab-option';
    const checkbox = document.createElement('input');
    checkbox.type = 'checkbox';
    checkbox.className = 'tab-check';
    checkbox.dataset.tabId = String(tab.id);
    checkbox.checked = tab.id === currentTabId;
    checkbox.addEventListener('change', updateSelectedTabsButton);
    const label = document.createElement('label');
    const title = document.createElement('span');
    title.className = 'tab-title';
    title.textContent = tab.title || '未命名页面';
    const url = document.createElement('span');
    url.className = 'tab-url';
    url.textContent = tab.url;
    label.append(title, url);
    row.append(checkbox, label);
    tabListNode.append(row);
  }
  updateSelectedTabsButton();
}

async function openTabPicker() {
  const current = await activeTab();
  const tabs = current?.windowId
    ? await chrome.tabs.query({ windowId: current.windowId })
    : await chrome.tabs.query({ windowType: 'normal' });
  availableTabs = tabs.filter(tab => /^https?:\/\//.test(tab.url || ''));
  renderTabPicker();
  tabPickerNode.hidden = false;
  statusNode.textContent = availableTabs.length >= 2
    ? '请选择要读取的标签页；未勾选的页面不会被读取。'
    : '当前窗口至少需要两个普通 HTTP(S) 标签页。';
}

async function readMemory() {
  const stored = await chrome.storage.local.get(MEMORY_KEY);
  return Array.isArray(stored[MEMORY_KEY]) ? stored[MEMORY_KEY] : [];
}

function memoryDate(timestamp) {
  try { return new Date(timestamp).toLocaleString(); } catch (_) { return ''; }
}

function renderMemory(records) {
  const query = memorySearchNode.value.trim().toLowerCase();
  const filtered = records.filter(record => {
    const haystack = [record.title, record.url, record.summary, record.excerpt,
      ...(record.tags || [])].join('\n').toLowerCase();
    return !query || haystack.includes(query);
  });
  memoryListNode.replaceChildren();
  for (const record of filtered) {
    const entry = document.createElement('div');
    entry.className = 'memory-entry';
    const title = document.createElement('a');
    title.className = 'memory-entry-title';
    title.textContent = record.title || record.url;
    title.href = /^https?:\/\//.test(record.url || '') ? record.url : '#';
    title.target = '_blank';
    title.rel = 'noopener noreferrer';
    const meta = document.createElement('p');
    meta.className = 'memory-entry-meta';
    meta.textContent = `${record.kind === 'selection' ? '选段' : '页面'} · ${memoryDate(record.savedAt)}${record.tags?.length ? ` · ${record.tags.join('、')}` : ''}`;
    const excerpt = document.createElement('p');
    excerpt.className = 'memory-entry-excerpt';
    excerpt.textContent = record.summary || record.excerpt || '';
    const actions = document.createElement('div');
    actions.className = 'memory-entry-actions';
    const open = document.createElement('button');
    open.type = 'button';
    open.textContent = '打开原页';
    open.addEventListener('click', () => {
      if (/^https?:\/\//.test(record.url || '')) chrome.tabs.create({ url: record.url });
    });
    const remove = document.createElement('button');
    remove.type = 'button';
    remove.textContent = '删除';
    remove.addEventListener('click', async () => {
      const next = (await readMemory()).filter(item => item.id !== record.id);
      await chrome.storage.local.set({ [MEMORY_KEY]: next });
      await refreshMemory();
    });
    actions.append(open, remove);
    entry.append(title, meta, excerpt, actions);
    memoryListNode.append(entry);
  }
  memoryStatusNode.textContent = filtered.length
    ? `显示 ${filtered.length} 条；数据只保存在此扩展的本地存储。`
    : (query ? '没有匹配的资料。' : '还没有保存资料。');
}

async function refreshMemory() {
  renderMemory(await readMemory());
}

async function saveMemoryRecord(record) {
  const records = await readMemory();
  const next = [record, ...records.filter(item => item.id !== record.id)].slice(0, 100);
  await chrome.storage.local.set({ [MEMORY_KEY]: next });
  memoryStatusNode.textContent = '已保存到本地资料库，不会上传。';
  if (!memoryPanelNode.hidden) renderMemory(next);
}

function newMemoryId() {
  return globalThis.crypto?.randomUUID?.() || `${Date.now()}-${Math.random().toString(16).slice(2)}`;
}

async function savePage() {
  if (!currentPage) return;
  const terms = (currentUnderstanding?.terms || []).map(item => item.term).filter(Boolean).slice(0, 8);
  await saveMemoryRecord({
    id: newMemoryId(), kind: 'page', title: currentPage.title || '未命名页面', url: currentPage.url,
    savedAt: Date.now(), summary: currentUnderstanding?.summary || '',
    excerpt: currentPage.content.slice(0, 4000), tags: terms,
  });
  statusNode.textContent = '已保存当前页面；可在“我的资料”中搜索。';
}

async function saveSelection() {
  if (!currentPage) return;
  const response = await send({ type: 'GET_SELECTION', tabId: currentTabId });
  const selection = response.selection || '';
  if (!selection) {
    selectionStatusNode.textContent = '当前没有选中的网页文字，无法保存选段。';
    return;
  }
  await saveMemoryRecord({
    id: newMemoryId(), kind: 'selection', title: `${currentPage.title || '当前页面'} · 选段`, url: currentPage.url,
    savedAt: Date.now(), summary: '', excerpt: selection, tags: [],
  });
  selectionStatusNode.textContent = `已保存选段（${selection.length} 字）到本地资料库。`;
}

async function toggleMemory() {
  memoryPanelNode.hidden = !memoryPanelNode.hidden;
  if (!memoryPanelNode.hidden) await refreshMemory();
}

function imageContextStorage() {
  return chrome.storage.session || chrome.storage.local;
}

async function loadImageContext() {
  const stored = await imageContextStorage().get(IMAGE_ASSISTANT_CONTEXT_KEY);
  const context = stored[IMAGE_ASSISTANT_CONTEXT_KEY];
  if (!context || !Array.isArray(context.lines) ||
      Date.now() - Number(context.createdAt || 0) > 10 * 60 * 1000 ||
      (currentTabId && context.tabId !== currentTabId && context.pageUrl !== currentPage?.url)) {
    pendingImageContext = null;
    imageUnderstandingNode.hidden = true;
    return;
  }
  pendingImageContext = context;
  imageUnderstandingMetaNode.textContent = `已本地识别 ${context.lines.length} 行文字；来源：${context.pageUrl || '当前页面'}`;
  imageUnderstandingNode.hidden = false;
  imageUnderstandingResultNode.hidden = true;
  understandImageNode.disabled = false;
}

function renderImageUnderstanding(result) {
  imageUnderstandingResultNode.replaceChildren();
  imageUnderstandingResultNode.hidden = false;
  const answer = document.createElement('p');
  answer.textContent = result.answer || '';
  imageUnderstandingResultNode.append(answer);
  for (const claim of result.claims || []) {
    const claimNode = document.createElement('div');
    claimNode.className = 'claim';
    const text = document.createElement('span');
    text.className = 'claim-text';
    text.textContent = claim.text;
    const quote = document.createElement('blockquote');
    quote.textContent = `OCR 原文：${claim.quote}`;
    claimNode.append(text, quote);
    imageUnderstandingResultNode.append(claimNode);
  }
}

async function understandImage() {
  if (!pendingImageContext) return;
  const text = pendingImageContext.lines.map(line => line.text).filter(Boolean).join('\n').slice(0, 20000);
  if (!text) {
    statusNode.textContent = '图片没有识别到文字。';
    return;
  }
  understandImageNode.disabled = true;
  statusNode.textContent = '正在基于本机 OCR 文字理解图片…';
  const page = {
    title: `图片：${currentPage?.title || '当前页面'}`,
    url: pendingImageContext.pageUrl || currentPage?.url || '',
    content: text,
    selection: text,
  };
  try {
    const response = await send({
      type: 'ANSWER_PAGE', tabId: pendingImageContext.tabId || currentTabId, page,
      question: '请解释这张图片表达的内容；如果是图表或界面，请说明关键结构、趋势、数字和不确定之处。',
      selection: text, history: [], mode: 'answer',
    });
    if (response.error) {
      statusNode.textContent = response.error === 'login_opened'
        ? '已打开 ChatGPT 授权页，完成后再点击“理解这张图”。'
        : `图片理解失败：${response.error}`;
      understandImageNode.disabled = false;
      return;
    }
    renderImageUnderstanding(response);
    statusNode.textContent = '图片理解已完成；发送的是本机 OCR 文字，不是图片文件。';
    await imageContextStorage().remove(IMAGE_ASSISTANT_CONTEXT_KEY);
    pendingImageContext = null;
  } catch (error) {
    statusNode.textContent = `图片理解失败：${error.message || '未知错误'}`;
    understandImageNode.disabled = false;
  }
}

function render(result) {
  currentUnderstanding = result;
  currentPage = result.page || currentPage;
  setInteractionEnabled(Boolean(currentPage));
  selectionStatusNode.textContent = '选中网页文字后可解释或改写；继续提问会复用本次页面快照。';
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
      const copy = document.createElement('button');
      copy.className = 'copy-button';
      copy.type = 'button';
      copy.textContent = '复制引用';
      copy.addEventListener('click', () => copyText(`${point.text}\n原文：${point.quote}`));
      item.append(copy);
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
  document.getElementById('comparison-timeline').replaceChildren();
  document.getElementById('comparison-timeline-block').hidden = true;
  document.getElementById('compare').disabled = true;
  tabPickerNode.hidden = true;
  compareSelectedTabsNode.disabled = true;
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
    const meta = document.createElement('p');
    meta.className = 'source-meta';
    meta.textContent = `质量参考：${Number.isInteger(item.score) ? item.score : '—'}/100 · ${item.kind || 'unknown'} · ${item.date || 'unknown'}`;
    const quality = document.createElement('p');
    quality.className = 'source-meta';
    quality.textContent = `评分依据：${item.quality_reason || '未提供'}`;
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
    const saveResearch = document.createElement('button');
    saveResearch.className = 'search-link';
    saveResearch.type = 'button';
    saveResearch.textContent = '加入研究清单';
    saveResearch.addEventListener('click', async () => {
      await saveMemoryRecord({
        id: newMemoryId(), kind: 'research', title: link.text || link.href, url: link.href,
        savedAt: Date.now(), summary: item.reason, excerpt: item.evidence,
        tags: ['研究', item.kind || 'unknown'],
      });
      saveResearch.textContent = '已加入研究清单';
      saveResearch.disabled = true;
    });
    card.append(selectWrap, meta, quality, reason, fit, evidence, caveat, saveResearch);
    sources.append(card);
  }
  updateCompareButton();
  document.getElementById('review-block').hidden = !sources.children.length;
}

async function highlightQuote(quote) {
  if (!currentTabId || !quote) return;
  const response = await send({ type: 'HIGHLIGHT_QUOTE', tabId: currentTabId, quote });
  statusNode.textContent = response.highlighted
    ? '已回到原文并高亮引用。'
    : '当前页面找不到这段原文，可能页面已更新。';
}

async function findKeyword() {
  const keyword = findKeywordNode.value.trim();
  if (!keyword) {
    statusNode.textContent = '请输入要查找的关键词。';
    findKeywordNode.focus();
    return;
  }
  await highlightQuote(keyword);
  if (currentTabId) statusNode.textContent = '已在当前网页定位并高亮关键词。';
}

function renderConversation() {
  conversationNode.replaceChildren();
  for (const entry of conversation) {
    const user = document.createElement('div');
    user.className = 'message user';
    const userLabel = document.createElement('span');
    userLabel.className = 'message-label';
    userLabel.textContent = '你的问题';
    user.append(userLabel, document.createTextNode(entry.question));
    const assistant = document.createElement('div');
    assistant.className = 'message assistant';
    const assistantLabel = document.createElement('span');
    assistantLabel.className = 'message-label';
    assistantLabel.textContent = '网页助手';
    assistant.append(assistantLabel, document.createTextNode(entry.result.answer));
    const copyAnswer = document.createElement('button');
    copyAnswer.className = 'copy-button';
    copyAnswer.type = 'button';
    copyAnswer.textContent = '复制回答';
    copyAnswer.addEventListener('click', () => copyText(entry.result.answer));
    assistant.append(copyAnswer);
    for (const claim of entry.result.claims || []) {
      const claimNode = document.createElement('div');
      claimNode.className = 'claim';
      const claimText = document.createElement('span');
      claimText.className = 'claim-text';
      claimText.textContent = claim.text;
      const quote = document.createElement('button');
      quote.className = 'quote-button';
      quote.type = 'button';
      quote.textContent = `原文：${claim.quote}（${claim.confidence}）`;
      quote.addEventListener('click', () => highlightQuote(claim.quote));
      claimNode.append(claimText, quote);
      assistant.append(claimNode);
    }
    if (entry.result.followups?.length) {
      const followups = document.createElement('p');
      followups.className = 'followups';
      followups.textContent = `可继续：${entry.result.followups.join('；')}`;
      assistant.append(followups);
    }
    conversationNode.append(user, assistant);
  }
}

function appendAnswer(question, result) {
  conversation.push({ question, result });
  conversation = conversation.slice(-8);
  renderConversation();
}

function setAnswerBusy(busy) {
  askNode.disabled = busy || !currentPage;
  explainSelectionNode.disabled = busy || !currentPage;
  simplifySelectionNode.disabled = busy || !currentPage;
}

async function askPage(mode = 'answer', questionOverride = '') {
  if (!currentPage) {
    statusNode.textContent = '请先点击“了解此页”。';
    return;
  }
  let question = questionOverride || questionNode.value.trim();
  let selection = '';
  if (mode !== 'answer') {
    const selected = await send({ type: 'GET_SELECTION', tabId: currentTabId });
    selection = selected.selection || '';
    if (!selection) {
      selectionStatusNode.textContent = '当前没有选中的网页文字。请先在网页中选中一段文字，再点击此按钮。';
      return;
    }
    question = mode === 'simplify'
      ? '请把我选中的内容改写成小白能懂的中文，并说明它实际意味着什么。'
      : '请解释我选中的内容，包括关键概念、前提和它在当前页面中的作用。';
    selectionStatusNode.textContent = `已带入选中文本（${selection.length} 字）；没有重新扫描整页。`;
  }
  if (!question) {
    statusNode.textContent = '请先输入问题。';
    questionNode.focus();
    return;
  }
  setAnswerBusy(true);
  statusNode.textContent = mode === 'answer' ? '正在基于页面快照回答…' : '正在解释选中文本…';
  const answerPage = mode === 'answer' ? currentPage : {
    title: currentPage.title,
    url: currentPage.url,
    content: selection,
    selection,
  };
  try {
    const response = await send({
      type: 'ANSWER_PAGE',
      tabId: currentTabId,
      page: answerPage,
      question,
      selection,
      history: conversation.slice(-6).map(entry => ({
        question: entry.question,
        answer: entry.result.answer,
      })),
      mode,
    });
    if (response.error) {
      statusNode.textContent = response.error === 'login_opened'
        ? '已打开 ChatGPT 授权页，完成后再点击“问此页”。'
        : `无法回答：${response.error}`;
      return;
    }
    appendAnswer(question, response);
    questionNode.value = mode === 'answer' ? '' : questionNode.value;
    statusNode.textContent = '已完成；引用按钮可以回到网页原文。';
  } catch (error) {
    statusNode.textContent = `回答失败：${error.message || '未知错误'}`;
  } finally {
    setAnswerBusy(false);
  }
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
  const timeline = document.getElementById('comparison-timeline');
  timeline.replaceChildren();
  for (const item of comparison.timeline || []) {
    const entry = document.createElement('div');
    entry.className = 'timeline-item';
    const date = document.createElement('span');
    date.className = 'timeline-date';
    date.textContent = `${item.date}：`;
    const sources = (item.source_indices || []).map(index => comparison.sources?.[index]?.title).filter(Boolean);
    entry.append(date, document.createTextNode(`${item.event}${sources.length ? `（来源：${sources.join('、')}）` : ''}`));
    timeline.append(entry);
  }
  document.getElementById('comparison-timeline-block').hidden = !timeline.children.length;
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
  currentPage = null;
  conversation = [];
  conversationNode.replaceChildren();
  setInteractionEnabled(false);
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
    setInteractionEnabled(Boolean(currentPage));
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

async function compareSelectedTabs() {
  const tabIds = [...document.querySelectorAll('.tab-check:checked')].map(node => Number(node.dataset.tabId));
  if (tabIds.length < 2 || tabIds.length > 5) return;
  compareSelectedTabsNode.disabled = true;
  compareTabsNode.disabled = true;
  compareNode.disabled = true;
  understandNode.disabled = true;
  researchNode.disabled = true;
  reviewNode.disabled = true;
  refreshNode.disabled = true;
  statusNode.textContent = '正在读取你勾选的标签页正文…';
  try {
    const response = await send({ type: 'COMPARE_TABS', tabIds });
    if (response.error) {
      statusNode.textContent = response.error === 'login_opened'
        ? '已打开 ChatGPT 授权页，完成后再点击“读取并对比”。'
        : `无法对比标签页：${response.error}`;
      return;
    }
    renderComparison(response);
    tabPickerNode.hidden = true;
    statusNode.textContent = '已完成；只读取了你勾选的标签页。';
  } catch (error) {
    statusNode.textContent = `对比失败：${error.message || '未知错误'}`;
  } finally {
    compareTabsNode.disabled = false;
    compareNode.disabled = false;
    understandNode.disabled = false;
    researchNode.disabled = false;
    reviewNode.disabled = false;
    refreshNode.disabled = false;
    updateSelectedTabsButton();
  }
}

async function refresh() {
  setPage(await activeTab());
  await loadImageContext();
}

understandNode.addEventListener('click', understand);
researchNode.addEventListener('click', research);
reviewNode.addEventListener('click', review);
compareNode.addEventListener('click', compareSources);
compareTabsNode.addEventListener('click', openTabPicker);
compareSelectedTabsNode.addEventListener('click', compareSelectedTabs);
memoryNode.addEventListener('click', toggleMemory);
memorySearchNode.addEventListener('input', refreshMemory);
clearMemoryNode.addEventListener('click', async () => {
  if (!window.confirm('确定清空本扩展保存的全部资料吗？')) return;
  await chrome.storage.local.set({ [MEMORY_KEY]: [] });
  await refreshMemory();
});
askNode.addEventListener('click', () => askPage('answer'));
explainSelectionNode.addEventListener('click', () => askPage('explain'));
simplifySelectionNode.addEventListener('click', () => askPage('simplify'));
savePageNode.addEventListener('click', savePage);
saveSelectionNode.addEventListener('click', saveSelection);
understandImageNode.addEventListener('click', understandImage);
copySummaryNode.addEventListener('click', () => copyText(currentUnderstanding?.summary || ''));
findKeywordButton.addEventListener('click', findKeyword);
findKeywordNode.addEventListener('keydown', event => {
  if (event.key === 'Enter') findKeyword();
});
refreshNode.addEventListener('click', refresh);
chrome.tabs.onActivated.addListener(refresh);
chrome.tabs.onUpdated.addListener((_tabId, changeInfo) => {
  if (changeInfo.status === 'complete') refresh();
});
chrome.storage.onChanged.addListener((updates, area) => {
  if ((area === 'session' || area === 'local') && updates[IMAGE_ASSISTANT_CONTEXT_KEY]) {
    loadImageContext();
  }
});
refresh();
