// Microsoft calendar accounts use the same picker as iCloud, Google and CalDAV.
function calMicrosoftKind(kind) { return kind === 'microsoft' || kind === 'm365'; }
function calMicrosoftDate(date) { return new Date(date + 'T00:00:00').toLocaleDateString(sysLocale()); }
function calMicrosoftLimit(date) { return escapeHtml(tk('calForm.msShownUntil', { date: calMicrosoftDate(date) })); }

function calMicrosoftExpiry(st) {
  const client = st && st.client;
  if (!client || !client.expiresSoon || !client.expires || !isCurrentUserAdmin()) return '';
  return `<p class="text-xs text-red-600 my-2">${escapeHtml(tk('calForm.msExpiresSoon', { date: calMicrosoftDate(client.expires) }))}</p>`;
}

function calMicrosoftHtml(kind, st, msg) {
  const client = st.client || {};
  const disabled = pinnCalSrcBusy ? ' disabled' : '';
  let html = msg + calMicrosoftExpiry(st);
  if (st.available && (!st.connected || st.error)) {
    html += `<button type="button" class="pcs-btn" id="pinnCalMsSignIn"${disabled}>${escapeHtml(tk('calForm.msSignIn'))}</button>`;
  }
  if (client.canSetUp) {
    const uri = client.redirectUri || location.origin + '/api/pinn/microsoft/callback';
    const setup = `<form id="pinnCalMsClient" autocomplete="off">
      <p class="pcs-links">${escapeHtml(tk('calForm.msSetUp')).replace('Microsoft Entra', '<a href="https://entra.microsoft.com" target="_blank" rel="noopener noreferrer">Microsoft Entra</a>')}</p>
      <small>${escapeHtml(tk('calForm.redirectUri'))} <button type="button" class="pcs-link" id="pinnCalMsCopy">${escapeHtml(tk('common.copy'))}</button></small>
      <code class="pcs-code" id="pinnCalMsUri">${escapeHtml(uri)}</code>
      <label>${escapeHtml(tk('calForm.msClientId'))}
        <input id="pinnCalMsId" type="text" required autocapitalize="off" spellcheck="false" /></label>
      <label>${escapeHtml(tk('calForm.clientSecret'))}
        <input id="pinnCalMsSecret" type="password" required autocomplete="new-password" /></label>
      <label>${escapeHtml(tk('calForm.msExpires'))}
        <input id="pinnCalMsExpires" type="date" required /></label>
      <button type="submit" class="pcs-btn"${disabled}>${escapeHtml(tk(pinnCalSrcBusy ? 'common.saving' : 'common.save'))}</button>
    </form>`;
    html += st.available
      ? `<details class="pcs-guide"><summary>Microsoft Entra · ${escapeHtml(tk('common.edit'))}</summary>${setup}</details>`
      : setup;
  } else if (!st.available) {
    html += `<p>${escapeHtml(tk('calForm.msAskAdmin'))}</p>`;
  }
  if (kind === 'm365' && Object.values(pinnCalSel[kind]).some(v => v === 'family' || v === 'selected')) {
    html += `<p class="pcs-box">${escapeHtml(tk('calForm.msShareWork'))}</p>`;
  }
  return html;
}

document.getElementById('pinnCalSourceBody').addEventListener('submit', async ev => {
  if (ev.target.id !== 'pinnCalMsClient') return;
  ev.preventDefault();
  if (pinnCalSrcBusy) return;
  const clientId = document.getElementById('pinnCalMsId').value.trim();
  const clientSecret = document.getElementById('pinnCalMsSecret').value;
  const expires = document.getElementById('pinnCalMsExpires').value;
  pinnCalSrcBusy = true;
  pinnCalSrcMsg = '';
  renderPinnCalSource();
  try {
    const res = await postJson('/api/pinn/calendar/accounts/microsoft-client', { clientId, clientSecret, expires, origin: location.origin });
    if (res.accounts) pinnCalAccounts = res.accounts; else await loadPinnCalAccounts();
    renderPinnCalAccounts();
  } catch (err) {
    pinnCalSrcMsg = pinnCalErrorText(err);
  } finally {
    pinnCalSrcBusy = false;
    renderPinnCalSource();
  }
});

document.getElementById('pinnCalSourceBody').addEventListener('click', async ev => {
  const copy = ev.target.closest('#pinnCalMsCopy');
  if (copy) {
    const uri = document.getElementById('pinnCalMsUri').textContent;
    copy.textContent = tk(await copyTextRobust(uri) ? 'common.copied' : 'common.actionFailed');
    return;
  }
  if (!ev.target.closest('#pinnCalMsSignIn') || pinnCalSrcBusy) return;
  pinnCalSrcBusy = true;
  pinnCalSrcMsg = '';
  renderPinnCalSource();
  try {
    const res = await postJson('/api/pinn/calendar/accounts/microsoft/start', { kind: pinnCalSource, origin: location.origin });
    if (!res.url || new URL(res.url).origin !== 'https://login.microsoftonline.com') throw new Error(tk('common.actionFailed'));
    location.href = res.url;
  } catch (err) {
    pinnCalSrcBusy = false;
    pinnCalSrcMsg = pinnCalErrorText(err);
    renderPinnCalSource();
  }
});

function calMicrosoftReturnFromUrl() {
  const url = new URL(location.href);
  const result = url.searchParams.get('microsoft');
  const kind = url.searchParams.get('kind');
  if (!calMicrosoftKind(kind) || (result !== 'connected' && result !== 'error')) return;
  const reason = pinnCalServerText(url.searchParams.get('reason') || '');
  for (const key of ['microsoft', 'kind', 'reason']) url.searchParams.delete(key);
  history.replaceState(null, '', url.pathname + url.search + url.hash);
  if (isCurrentUserGuest()) return;
  setView('settings');
  openSettingsCard('pinnCalSettings');
  openPinnCalModal(null, { source: kind, msg: result === 'connected' ? tk('calForm.signedIn') : reason || tk('common.actionFailed') });
}

(window.PINN_PARTS = window.PINN_PARTS || []).push('calendarmicrosoft');
