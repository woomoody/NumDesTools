const understandNode = document.getElementById('understand');
const refreshNode = document.getElementById('refresh');
const statusNode = document.getElementById('status');
const resultNode = document.getElementById('result');
const titleNode = document.getElementById('page-title');
const urlNode = document.getElementById('page-url');

const send = message => new Promise(resolve => {
  chrome.runtime.sendMessage(message, answer => {
    resolve(chrome.runtime.lastError ? { error: 'service_offline' } : (answer || { error: 'service_offline' }));
  });
});

async function activeTab() {
  const [tab] = await chrome.tabs.query({ active: true, lastFocusedWindow: true });
  return tab;
}

function setPage(tab) {
  titleNode.textContent = tab?.title || '当前页面';
  urlNode.textContent = tab?.url || '';
  urlNode.href = /^https?:\/\//.test(tab?.url || '') ? tab.url : '#';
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
  resultNode.hidden = false;
}

async function understand() {
  understandNode.disabled = true;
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

async function refresh() {
  setPage(await activeTab());
}

understandNode.addEventListener('click', understand);
refreshNode.addEventListener('click', refresh);
refresh();
