(() => {
  const qs = new URLSearchParams(window.location.search);
  const gatewayToken = qs.get('token') || qs.get('_sidecar_token') || '';
  const queryTheme = qs.get('theme');

  function withToken(url) {
    if (!gatewayToken) return url;
    const sep = url.includes('?') ? '&' : '?';
    return `${url}${sep}token=${encodeURIComponent(gatewayToken)}`;
  }

  // Automatic theme sync: query override -> Antigravity host signals -> OS prefers-color-scheme
  const darkMedia = window.matchMedia('(prefers-color-scheme: dark)');
  let hostConfiguredMode = 'system';
  let postMessageTheme = '';

  function schemeFromCssColor(raw) {
    if (!raw || !CSS.supports('color', raw)) return '';
    const canvas = document.createElement('canvas');
    canvas.width = canvas.height = 1;
    const ctx = canvas.getContext('2d', { willReadFrequently: true });
    if (!ctx) return '';
    ctx.fillStyle = raw;
    ctx.fillRect(0, 0, 1, 1);
    const [r, g, b, a] = ctx.getImageData(0, 0, 1, 1).data;
    if (a < 250) return '';
    return 0.2126 * r + 0.7152 * g + 0.0722 * b >= 145 ? 'light' : 'dark';
  }

  function applyResolvedTheme() {
    const root = document.documentElement;
    if (queryTheme === 'dark' || queryTheme === 'light') {
      root.dataset.theme = queryTheme;
      return;
    }
    if (postMessageTheme === 'dark' || postMessageTheme === 'light') {
      root.dataset.theme = postMessageTheme;
      return;
    }
    const hostAttr = root.dataset.hostTheme;
    if (hostAttr === 'dark' || hostAttr === 'light') {
      root.dataset.theme = hostAttr;
      return;
    }
    const injectedBg = getComputedStyle(root).getPropertyValue('--background').trim()
      || getComputedStyle(root).getPropertyValue('--color-background-primary').trim();
    const cssScheme = schemeFromCssColor(injectedBg);
    if (cssScheme) {
      root.dataset.theme = cssScheme;
      return;
    }
    if (hostConfiguredMode === 'dark' || hostConfiguredMode === 'light') {
      root.dataset.theme = hostConfiguredMode;
      return;
    }
    root.dataset.theme = darkMedia.matches ? 'dark' : 'light';
  }

  async function syncHostTheme() {
    if (queryTheme === 'dark' || queryTheme === 'light') return;
    const res = await api('/api/theme', { method: 'GET' });
    if (res.ok && (res.mode === 'dark' || res.mode === 'light' || res.mode === 'system')) {
      hostConfiguredMode = res.mode;
      applyResolvedTheme();
    }
  }

  darkMedia.addEventListener('change', () => applyResolvedTheme());
  window.addEventListener('outlook:host-theme', (ev) => {
    if (ev.detail === 'dark' || ev.detail === 'light') {
      postMessageTheme = ev.detail;
      applyResolvedTheme();
    }
  });
  new MutationObserver(() => applyResolvedTheme()).observe(document.documentElement, {
    attributes: true,
    attributeFilter: ['style', 'class', 'data-host-theme'],
  });
  window.addEventListener('focus', () => void syncHostTheme());
  document.addEventListener('visibilitychange', () => {
    if (!document.hidden) void syncHostTheme();
  });
  applyResolvedTheme();

  const brandLogo = document.getElementById('brand-logo');
  if (brandLogo && gatewayToken) {
    brandLogo.src = withToken('/logo.svg');
  }

  async function api(path, options = {}) {
    const authHeaders = gatewayToken ? { 'X-Sidecar-Token': gatewayToken } : {};
    const res = await fetch(withToken(path), {
      headers: { 'Content-Type': 'application/json', ...authHeaders, ...(options.headers || {}) },
      ...options,
    });
    const data = await res.json().catch(() => ({ ok: false, error: `HTTP ${res.status}` }));
    if (!res.ok && data.ok !== false) {
      data.ok = false;
      data.error = data.error || `HTTP ${res.status}`;
    }
    return data;
  }

  if (!('closedBy' in HTMLDialogElement.prototype)) {
    const outside = (e, dialog) => {
      const r = dialog.getBoundingClientRect();
      return e.clientX < r.left || e.clientX > r.right || e.clientY < r.top || e.clientY > r.bottom;
    };
    for (const dialog of document.querySelectorAll('dialog[closedby="any"]')) {
      let pressedOutside = false;
      dialog.addEventListener('pointerdown', (e) => { pressedOutside = outside(e, dialog); });
      dialog.addEventListener('pointerup', (e) => { if (pressedOutside && outside(e, dialog)) dialog.close(); });
    }
  }

  const announcer = document.createElement('div');
  announcer.setAttribute('aria-live', 'polite');
  announcer.classList.add('visually-hidden');
  document.body.append(announcer);
  let announceTimer;
  const flagged = new WeakSet();

  function linkError(el, shown) {
    const errorId = el.dataset.error;
    if (!errorId) return;
    const ids = (el.getAttribute('aria-describedby') || '').split(/\s+/).filter((id) => id && id !== errorId);
    if (shown) ids.push(errorId);
    if (ids.length) el.setAttribute('aria-describedby', ids.join(' '));
    else el.removeAttribute('aria-describedby');
  }

  function syncAria(el, announce = false) {
    if (!el.matches?.('input, select, textarea')) return;
    const supportsUserInvalid = CSS.supports('selector(:user-invalid)');
    const invalid = supportsUserInvalid ? el.matches(':user-invalid') : el.classList.contains('user-invalid-fallback');
    if (invalid) {
      el.setAttribute('aria-invalid', 'true');
      linkError(el, true);
      flagged.add(el);
      if (announce && el.dataset.error) {
        const errNode = document.getElementById(el.dataset.error);
        if (errNode) {
          clearTimeout(announceTimer);
          announcer.textContent = '';
          announceTimer = setTimeout(() => { announcer.textContent = errNode.textContent.trim(); }, 350);
        }
      }
    } else if (flagged.has(el) || el.getAttribute('aria-invalid') !== 'true') {
      el.setAttribute('aria-invalid', 'false');
      linkError(el, false);
      flagged.delete(el);
    }
  }

  document.querySelectorAll('input, select, textarea').forEach((el) => {
    el.setAttribute('aria-invalid', 'false');
  });
  document.addEventListener('blur', (e) => syncAria(e.target, true), true);
  document.addEventListener('input', (e) => {
    if (e.target.hasAttribute('aria-invalid')) syncAria(e.target);
  });
  document.addEventListener('invalid', (e) => {
    if (!CSS.supports('selector(:user-invalid)')) {
      e.target.classList.add('user-invalid-fallback');
    }
    syncAria(e.target, false);
  }, true);

  const statusPill = document.getElementById('status-pill');
  const missingBanner = document.getElementById('missing-banner');
  const btnReset = document.getElementById('btn-reset');
  const configForm = document.getElementById('config-form');
  const inputClientId = document.getElementById('client-id');
  const selectTenant = document.getElementById('tenant');
  const selectAccess = document.getElementById('access-mode');
  const advancedSection = document.getElementById('advanced-section');
  const selectCloud = document.getElementById('cloud');
  const inputCustomTenant = document.getElementById('custom-tenant');
  const modeNote = document.getElementById('mode-note');
  const btnSave = document.getElementById('btn-save');
  const accountBody = document.getElementById('account-body');
  const devicePanel = document.getElementById('device-panel');
  const deviceCode = document.getElementById('device-code');
  const deviceMsg = document.getElementById('device-msg');
  const deviceLink = document.getElementById('device-link');
  const btnCopyCode = document.getElementById('btn-copy-code');
  const btnCancelLogin = document.getElementById('btn-cancel-login');
  const fallbackDialog = document.getElementById('fallback-dialog');
  const btnFallbackSignin = document.getElementById('btn-fallback-signin');
  const switchDialog = document.getElementById('switch-dialog');
  const switchClearTokens = document.getElementById('switch-clear-tokens');
  const resetDialog = document.getElementById('reset-dialog');
  const toastEl = document.getElementById('toast');

  let currentState = null;
  let pollTimer = null;
  let toastTimer = null;

  function showToast(msg) {
    toastEl.textContent = msg;
    toastEl.hidden = false;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => { toastEl.hidden = true; }, 3000);
  }

  function initialsOf(name, email) {
    const src = (name || email || '?').trim();
    const parts = src.split(/\s+/).filter(Boolean);
    if (parts.length >= 2) return (parts[0][0] + parts[1][0]).toUpperCase();
    return src.slice(0, 2).toUpperCase();
  }

  function effectiveTenant() {
    const custom = inputCustomTenant.value.trim();
    return custom || selectTenant.value;
  }

  function renderAccount(st) {
    accountBody.innerHTML = '';

    if (!st.configured) {
      const p = document.createElement('p');
      p.className = 'empty-state';
      p.textContent = 'Save a Client ID above to connect your Microsoft account.';
      accountBody.append(p);
      return;
    }

    if (st.gui_oauth_active) {
      const p = document.createElement('p');
      p.className = 'empty-state';
      p.textContent = 'Multi-account OAuth is active. Manage accounts from Plugins > Installed > Outlook.';
      accountBody.append(p);
      return;
    }

    const accounts = st.accounts || [];
    if (accounts.length > 0) {
      const active = accounts.find((a) => a.active) || accounts[0];
      const card = document.createElement('div');
      card.className = 'profile-card';

      const left = document.createElement('div');
      left.className = 'profile-left';

      const avatar = document.createElement('div');
      avatar.className = 'avatar';
      avatar.textContent = initialsOf(active.display_name, active.email);

      const meta = document.createElement('div');
      meta.className = 'profile-meta';

      const nameEl = document.createElement('div');
      nameEl.className = 'profile-name';
      nameEl.textContent = active.display_name || active.email;

      const emailEl = document.createElement('div');
      emailEl.className = 'profile-email';
      emailEl.textContent = active.email;

      meta.append(nameEl, emailEl);
      left.append(avatar, meta);

      const badge = document.createElement('span');
      badge.className = 'badge badge-ok';
      badge.textContent = 'Connected';

      card.append(left, badge);

      const actions = document.createElement('div');
      actions.className = 'account-actions';

      const btnSwitch = document.createElement('button');
      btnSwitch.type = 'button';
      btnSwitch.className = 'btn btn-soft';
      btnSwitch.textContent = 'Switch Account';
      btnSwitch.addEventListener('click', () => void startDeviceLogin());

      const btnOut = document.createElement('button');
      btnOut.type = 'button';
      btnOut.className = 'btn btn-danger-soft';
      btnOut.textContent = 'Sign Out';
      btnOut.addEventListener('click', () => void signOut());

      actions.append(btnSwitch, btnOut);
      accountBody.append(card, actions);
      return;
    }

    const p = document.createElement('p');
    p.className = 'empty-state';
    p.textContent = 'Sign in with Microsoft to access your inbox and calendar.';

    const actions = document.createElement('div');
    actions.className = 'account-actions';

    const btnIn = document.createElement('button');
    btnIn.type = 'button';
    btnIn.className = 'btn btn-primary';
    btnIn.textContent = 'Sign In';
    btnIn.addEventListener('click', () => void startDeviceLogin());

    actions.append(btnIn);
    accountBody.append(p, actions);
  }

  function renderDeviceLogin(dl) {
    if (!dl || dl.state === 'idle') {
      devicePanel.hidden = true;
      stopPolling();
      return;
    }
    devicePanel.hidden = false;
    deviceCode.textContent = dl.user_code || '--------';
    deviceMsg.textContent = dl.message || '';
    deviceLink.href = dl.verification_uri || 'https://www.microsoft.com/link';
    btnCopyCode.disabled = !dl.user_code;

    if (dl.state === 'starting' || dl.state === 'pending') {
      startPolling();
    } else {
      stopPolling();
      if (dl.state === 'completed') {
        showToast(dl.message || 'Signed in');
        void loadStatus(false);
      }
    }
  }

  function renderState(data, hydrateForm = true) {
    currentState = data;
    if (data.host_theme === 'dark' || data.host_theme === 'light' || data.host_theme === 'system') {
      hostConfiguredMode = data.host_theme;
      applyResolvedTheme();
    }
    const st = data.status || {};

    missingBanner.hidden = Boolean(st.configured);
    btnReset.hidden = !st.configured;

    if (!st.configured) {
      statusPill.className = 'badge badge-err';
      statusPill.textContent = 'Setup Required';
      modeNote.hidden = true;
    } else if (st.gui_oauth_active) {
      statusPill.className = 'badge badge-ok';
      statusPill.textContent = 'Multi-Account';
      modeNote.hidden = false;
      modeNote.className = 'mode-note mode-note-ok';
      modeNote.textContent = 'Multi-account GUI OAuth active · Manage accounts in Plugins > Outlook';
    } else {
      statusPill.className = st.signed_in ? 'badge badge-ok' : 'badge badge-warn';
      statusPill.textContent = st.signed_in ? 'Connected' : 'Single-User Mode';
      modeNote.hidden = false;
      modeNote.className = 'mode-note mode-note-warn';
      modeNote.textContent = 'Single-user mode active · Loopback not supported by this Client ID';
    }

    if (hydrateForm) {
      inputClientId.value = st.client_id || '';
      const t = st.tenant || 'consumers';
      if (['consumers', 'common', 'organizations'].includes(t)) {
        selectTenant.value = t;
        inputCustomTenant.value = '';
      } else {
        selectTenant.value = 'common';
        inputCustomTenant.value = t;
        advancedSection.open = true;
      }
      selectAccess.value = st.readonly ? 'readonly' : 'readwrite';
      selectCloud.value = st.cloud || 'global';
      if (st.cloud && st.cloud !== 'global') {
        advancedSection.open = true;
      }
    }

    renderAccount(st);
    renderDeviceLogin(data.device_login);
  }

  async function loadStatus(hydrateForm = true) {
    const data = await api('/api/status', { method: 'GET' });
    if (data.ok) renderState(data, hydrateForm);
    else showToast(data.error || 'Could not load status');
  }

  function startPolling() {
    if (pollTimer) return;
    pollTimer = setInterval(async () => {
      const res = await api('/api/device-login/status', { method: 'GET' });
      if (res.ok) renderDeviceLogin(res.device_login);
    }, 2500);
  }

  function stopPolling() {
    if (pollTimer) {
      clearInterval(pollTimer);
      pollTimer = null;
    }
  }

  async function performSave(clearAccounts) {
    btnSave.disabled = true;
    btnSave.textContent = 'Saving...';
    try {
      const res = await api('/api/config', {
        method: 'POST',
        body: JSON.stringify({
          client_id: inputClientId.value.trim(),
          tenant: effectiveTenant(),
          cloud: selectCloud.value,
          readonly: selectAccess.value === 'readonly',
          clear_accounts: clearAccounts,
        }),
      });
      if (!res.ok) {
        showToast(res.error || 'Could not save settings');
        return;
      }
      renderState(res, true);
      const r = res.result || {};
      if (r.fallback_triggered) {
        btnFallbackSignin.hidden = Boolean(res.status?.signed_in);
        fallbackDialog.showModal();
      } else if (r.gui_oauth_active) {
        showToast('Saved · Multi-account GUI OAuth enabled');
      } else {
        showToast('Settings saved');
      }
    } finally {
      btnSave.disabled = false;
      btnSave.textContent = 'Save';
    }
  }

  configForm.addEventListener('submit', async (e) => {
    e.preventDefault();
    if (!inputClientId.reportValidity()) return;
    const prevCid = (currentState?.status?.client_id || '').trim().toLowerCase();
    const newCid = inputClientId.value.trim().toLowerCase();
    const signedIn = Boolean(currentState?.status?.signed_in);

    if (prevCid && prevCid !== newCid && signedIn) {
      switchClearTokens.checked = true;
      switchDialog.showModal();
      return;
    }
    await performSave(false);
  });

  switchDialog.addEventListener('close', () => {
    const val = switchDialog.returnValue;
    switchDialog.returnValue = '';
    if (val === 'confirm') void performSave(switchClearTokens.checked);
  });

  fallbackDialog.addEventListener('close', () => {
    const val = fallbackDialog.returnValue;
    fallbackDialog.returnValue = '';
    if (val === 'login') void startDeviceLogin();
  });

  btnReset.addEventListener('click', () => resetDialog.showModal());

  resetDialog.addEventListener('close', async () => {
    const val = resetDialog.returnValue;
    resetDialog.returnValue = '';
    if (val === 'confirm') {
      const res = await api('/api/config/clear', { method: 'POST', body: '{}' });
      if (res.ok) {
        renderState(res, true);
        showToast('Setup reset');
      }
    }
  });

  async function startDeviceLogin() {
    const res = await api('/api/device-login/start', { method: 'POST', body: '{}' });
    if (res.ok) renderDeviceLogin(res.device_login);
    else showToast(res.error || 'Could not start sign-in');
  }

  async function signOut() {
    const res = await api('/api/logout', { method: 'POST', body: '{}' });
    if (res.ok) {
      renderState(res, false);
      showToast('Signed out');
    }
  }

  btnCancelLogin.addEventListener('click', async () => {
    const res = await api('/api/device-login/cancel', { method: 'POST', body: '{}' });
    if (res.ok) renderDeviceLogin(res.device_login);
  });

  btnCopyCode.addEventListener('click', async () => {
    const code = deviceCode.textContent.trim();
    if (!code || code === '--------') return;
    try {
      await navigator.clipboard.writeText(code);
      showToast(`Copied ${code}`);
    } catch {
      showToast(`Code: ${code}`);
    }
  });

  void loadStatus(true);
})();
