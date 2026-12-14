(function(root) {
  'use strict';

  const STORAGE_KEY_CFG = 'class_election_cfg_v1';
  const STORAGE_KEY_ADMIN_TOKEN = 'class_election_admin_token_v1';
  const STORAGE_KEY_GOOGLE_TOKEN = 'class_election_google_token_v1';

  function getSavedOverrides() {
    try {
      return JSON.parse(localStorage.getItem(STORAGE_KEY_CFG) || '{}');
    } catch (e) {
      return {};
    }
  }

  function getConfig() {
    const base = root.ELECTION_CONFIG || {};
    const over = getSavedOverrides();
    return {
      gasUrl: (over.gasUrl || base.GAS_WEBAPP_URL || '').trim(),
      googleClientId: (over.googleClientId || base.GOOGLE_CLIENT_ID || '').trim(),
      classTitle: (over.classTitle || base.CLASS_TITLE || '班級幹部即時投開票系統').trim()
    };
  }

  function saveOverrides(next) {
    const cur = getSavedOverrides();
    const merged = Object.assign({}, cur, next);
    localStorage.setItem(STORAGE_KEY_CFG, JSON.stringify(merged));
  }

  function getAdminToken() {
    return sessionStorage.getItem(STORAGE_KEY_ADMIN_TOKEN) || '';
  }

  function setAdminToken(token) {
    if (token) sessionStorage.setItem(STORAGE_KEY_ADMIN_TOKEN, token);
    else sessionStorage.removeItem(STORAGE_KEY_ADMIN_TOKEN);
  }

  function getGoogleToken() {
    return sessionStorage.getItem(STORAGE_KEY_GOOGLE_TOKEN) || '';
  }

  function setGoogleToken(token) {
    if (token) sessionStorage.setItem(STORAGE_KEY_GOOGLE_TOKEN, token);
    else sessionStorage.removeItem(STORAGE_KEY_GOOGLE_TOKEN);
  }

  async function apiGet(action) {
    const { gasUrl } = getConfig();
    if (!gasUrl) throw new Error('尚未設定 GAS 網頁應用程式網址');
    const sep = gasUrl.indexOf('?') === -1 ? '?' : '&';
    const url = gasUrl + sep + 'action=' + encodeURIComponent(action) + '&_t=' + Date.now();
    const resp = await fetch(url, { method: 'GET', cache: 'no-store' });
    if (!resp.ok) throw new Error('連線伺服器失敗（HTTP ' + resp.status + '）');
    const data = await resp.json();
    if (data && data.ok === false) throw new Error(data.error || '操作失敗');
    return data;
  }

  async function apiPost(action, payload) {
    const { gasUrl } = getConfig();
    if (!gasUrl) throw new Error('尚未設定 GAS 網頁應用程式網址');
    const body = Object.assign({ action: action }, payload || {});
    const resp = await fetch(gasUrl, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(body)
    });
    if (!resp.ok) throw new Error('連線伺服器失敗（HTTP ' + resp.status + '）');
    const data = await resp.json();
    if (data && data.authError) {
      setAdminToken('');
      const err = new Error(data.error || '管理員登入已逾時');
      err.authError = true;
      throw err;
    }
    if (data && data.ok === false) {
      const err = new Error(data.error || '操作失敗');
      err.data = data;
      throw err;
    }
    return data;
  }

  async function adminPost(action, payload) {
    const adminToken = getAdminToken();
    return apiPost(action, Object.assign({}, payload || {}, { adminToken: adminToken }));
  }

  root.ElectionAPI = {
    getConfig: getConfig,
    saveOverrides: saveOverrides,
    getAdminToken: getAdminToken,
    setAdminToken: setAdminToken,
    getGoogleToken: getGoogleToken,
    setGoogleToken: setGoogleToken,
    apiGet: apiGet,
    apiPost: apiPost,
    adminPost: adminPost
  };
})(window);
