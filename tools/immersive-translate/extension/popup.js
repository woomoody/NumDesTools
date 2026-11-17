const statusNode = document.getElementById('status');
const modelNode = document.getElementById('model');
const loginNode = document.getElementById('login');
const logoutNode = document.getElementById('logout');
const translateNode = document.getElementById('translate');
const ctrlNode = document.getElementById('ctrl-a');
const scopeNode = document.getElementById('scope');
const imageAutoNode = document.getElementById('image-auto');
const assistantNode = document.getElementById('open-assistant');

const send = message => new Promise(resolve => {
  chrome.runtime.sendMessage(message, answer => {
    resolve(chrome.runtime.lastError ? { error: 'service_offline' } : (answer || { error: 'service_offline' }));
  });
});

async function refresh() {
  const shortcut = await chrome.storage.local.get(['ctrlAEnabled', 'imageAutoEnabled']);
  ctrlNode.checked = shortcut.ctrlAEnabled !== false;
  imageAutoNode.checked = shortcut.imageAutoEnabled !== false;
  const info = await send({ type: 'STATUS' });
  if (info.error) {
    statusNode.textContent = '本地服务未启动。请双击 start-hidden.vbs。';
    loginNode.disabled = true;
    logoutNode.disabled = true;
    translateNode.disabled = true;
    return;
  }
  loginNode.disabled = false;
  translateNode.disabled = false;
  logoutNode.disabled = !info.signed_in;
  statusNode.textContent = info.signed_in ? `已登录：${info.account}` : '未登录；点击登录，或直接翻译时自动跳转授权。';
  modelNode.replaceChildren();
  modelNode.disabled = true;
  if (info.signed_in) {
    const catalog = await send({ type: 'MODELS' });
    if (Array.isArray(catalog.models) && catalog.models.length) {
      const { model: saved, modelExplicit } = await chrome.storage.local.get(['model', 'modelExplicit']);
      for (const name of catalog.models) {
        const option = new Option(name === 'gpt-6.1-terra' ? `${name} · 快速（推荐）` : name, name);
        modelNode.add(option);
      }
      const implicitSol = saved === 'gpt-6.1-sol' && modelExplicit !== true;
      modelNode.value = !implicitSol && catalog.models.includes(saved) ? saved :
        (catalog.models.includes('gpt-6.1-terra') ? 'gpt-6.1-terra' :
          (catalog.models.includes('gpt-6.1-sol') ? 'gpt-6.1-sol' : catalog.models[0]));
      modelNode.disabled = false;
    } else {
      statusNode.textContent = '已登录，但模型列表暂时不可用；请稍后重试。';
    }
  }
  const [tab] = await chrome.tabs.query({ active: true, currentWindow: true });
  if (tab?.id && /^https?:\/\//.test(tab.url || '')) {
    try {
      const state = await chrome.tabs.sendMessage(tab.id, { type: 'PAGE_STATE' });
      translateNode.textContent = state.enabled ? '显示原文' : '翻译当前页';
      scopeNode.value = state.scope || 'smart';
    } catch (_) {
      translateNode.textContent = '翻译当前页';
    }
  }
}

loginNode.addEventListener('click', async () => {
  loginNode.disabled = true;
  statusNode.textContent = '正在打开官方 ChatGPT 授权页…';
  const answer = await send({ type: 'LOGIN' });
  if (answer.login_opened) {
    statusNode.textContent = '请在新标签页完成本人授权；完成后可返回此处翻译。';
  } else {
    statusNode.textContent = '无法打开授权页；请确认本地服务仍在运行。';
  }
  loginNode.disabled = false;
});

logoutNode.addEventListener('click', async () => {
  logoutNode.disabled = true;
  const result = await send({ type: 'LOGOUT' });
  await chrome.storage.local.remove(['model', 'modelExplicit']);
  await refresh();
  if (result.signed_in === false && !result.remote_revoked) {
    statusNode.textContent = '本机已退出；远端撤销未确认，请在 ChatGPT 设置中检查连接。';
  }
});

modelNode.addEventListener('change', async () => {
  await chrome.storage.local.set({ model: modelNode.value, modelExplicit: true });
});

ctrlNode.addEventListener('change', async () => {
  await chrome.storage.local.set({ ctrlAEnabled: ctrlNode.checked });
});

imageAutoNode.addEventListener('change', async () => {
  await chrome.storage.local.set({ imageAutoEnabled: imageAutoNode.checked });
});

scopeNode.addEventListener('change', async () => {
  const [tab] = await chrome.tabs.query({ active: true, currentWindow: true });
  try {
    await chrome.tabs.sendMessage(tab.id, { type: 'PAGE_SCOPE', scope: scopeNode.value });
  } catch (_) {
    statusNode.textContent = '当前网页无法切换范围，请刷新网页后重试。';
  }
});

translateNode.addEventListener('click', async () => {
  translateNode.disabled = true;
  const [tab] = await chrome.tabs.query({ active: true, currentWindow: true });
  if (!tab?.id || !/^https?:\/\//.test(tab.url || '')) {
    statusNode.textContent = '当前标签页无法注入；请打开普通网页。';
    translateNode.disabled = false;
    return;
  }
  try {
    let state;
    try {
      state = await chrome.tabs.sendMessage(tab.id, { type: 'PAGE_TOGGLE' });
    } catch (_) {
      await chrome.scripting.executeScript({ target: { tabId: tab.id }, files: ['visible_image_overlay.js', 'content.js'] });
      state = await chrome.tabs.sendMessage(tab.id, { type: 'PAGE_TOGGLE' });
    }
    translateNode.textContent = state.enabled ? '显示原文' : '翻译当前页';
    window.close();
  } catch (_) {
    statusNode.textContent = '当前网页不允许注入翻译脚本。';
    translateNode.disabled = false;
  }
});

assistantNode.addEventListener('click', async () => {
  assistantNode.disabled = true;
  try {
    const [tab] = await chrome.tabs.query({ active: true, currentWindow: true });
    if (!tab?.windowId) throw new Error('当前窗口不可用');
    await chrome.sidePanel.open({ windowId: tab.windowId });
    window.close();
  } catch (_) {
    statusNode.textContent = '无法打开网页助手，请确认 Chrome 支持 Side Panel。';
    assistantNode.disabled = false;
  }
});

refresh();
