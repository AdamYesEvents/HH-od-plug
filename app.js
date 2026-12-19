const msalInstance = new msal.PublicClientApplication(msalConfig);
let account = null;
let siteId = null;
let currentPath = '/Jobs';

// Origins allowed to open this page as an auth bridge and receive the
// resulting access token via postMessage. Extend as other HireHop surfaces
// ship (e.g. project pages on another host).
const OPENER_ORIGIN_ALLOWLIST = [
  'https://myhirehop.com',
];
const OPENER_ORIGIN_KEY = 'hh-od-opener-origin';

function validatedOpenerOrigin(raw) {
  return OPENER_ORIGIN_ALLOWLIST.indexOf(raw) === -1 ? null : raw;
}

async function init() {
  await msalInstance.initialize();
  const redirectResponse = await msalInstance.handleRedirectPromise();
  const inPopup = !!(window.opener && window.opener !== window);

  // Popup = auth bridge for the HireHop plugin. Two states:
  //   (a) just redirected back from Microsoft -> relay to opener, close.
  //   (b) just opened with ?auth=1 -> kick off same-origin loginRedirect.
  if (inPopup) {
    if (redirectResponse) {
      const target = validatedOpenerOrigin(sessionStorage.getItem(OPENER_ORIGIN_KEY));
      sessionStorage.removeItem(OPENER_ORIGIN_KEY);
      if (target) {
        window.opener.postMessage({
          type: 'hh-od-auth',
          accessToken: redirectResponse.accessToken,
          account: redirectResponse.account,
          expiresOn: redirectResponse.expiresOn,
          scopes: redirectResponse.scopes,
        }, target);
      }
      window.close();
      return;
    }
    const params = new URLSearchParams(location.search);
    if (params.get('auth') === '1') {
      const target = validatedOpenerOrigin(params.get('origin'));
      if (!target) {
        document.body.textContent = 'Refused: opener origin not allowed.';
        return;
      }
      sessionStorage.setItem(OPENER_ORIGIN_KEY, target);
      await msalInstance.loginRedirect(loginRequest);
      return;
    }
    return;
  }

  // Direct visit — dev-harness flow.
  try {
    const res = await msalInstance.ssoSilent(loginRequest);
    account = res.account;
  } catch {
    try {
      const res = await msalInstance.loginPopup(loginRequest);
      account = res.account;
    } catch (err) {
      return showError('Sign-in failed: ' + err.message);
    }
  }

  msalInstance.setActiveAccount(account);
  document.getElementById('user').textContent = account.username;

  try {
    siteId = (await graphGet(graphSitePath)).id;
  } catch (err) {
    return showError('Could not resolve SharePoint site: ' + err.message);
  }

  navigate(currentPath);
}

async function getToken() {
  try {
    const res = await msalInstance.acquireTokenSilent({ ...loginRequest, account });
    return res.accessToken;
  } catch {
    const res = await msalInstance.acquireTokenPopup(loginRequest);
    return res.accessToken;
  }
}

async function graphGet(path) {
  const token = await getToken();
  const res = await fetch(graphBase + path, { headers: { Authorization: 'Bearer ' + token } });
  if (!res.ok) throw new Error('Graph ' + res.status + ': ' + (await res.text()));
  return res.json();
}

async function navigate(path) {
  currentPath = path;
  renderBreadcrumb(path);
  const listEl = document.getElementById('list');
  listEl.innerHTML = '<li class="status">Loading…</li>';
  try {
    const data = await graphGet(`/sites/${siteId}/drive/root:${path}:/children`);
    renderItems(data.value, path);
  } catch (e) {
    listEl.innerHTML = '<li class="status error"></li>';
    listEl.firstChild.textContent = e.message;
  }
}

function renderItems(items, basePath) {
  const listEl = document.getElementById('list');
  listEl.innerHTML = '';
  items.sort((a, b) => {
    const af = !!a.folder, bf = !!b.folder;
    if (af !== bf) return af ? -1 : 1;
    return a.name.localeCompare(b.name);
  });
  if (items.length === 0) {
    listEl.innerHTML = '<li class="status">Empty folder</li>';
    return;
  }
  for (const item of items) {
    const li = document.createElement('li');
    li.className = item.folder ? 'folder' : 'file';
    const name = document.createElement('span');
    name.className = 'name';
    name.textContent = item.name;
    const modified = document.createElement('span');
    modified.className = 'modified';
    modified.textContent = new Date(item.lastModifiedDateTime).toLocaleString();
    li.append(name, modified);
    if (item.folder) {
      li.addEventListener('click', () => navigate(basePath + '/' + item.name));
    }
    listEl.appendChild(li);
  }
}

function renderBreadcrumb(path) {
  const crumb = document.getElementById('crumb');
  crumb.innerHTML = '';
  const parts = path.split('/').filter(Boolean);
  let acc = '';
  parts.forEach((part, i) => {
    if (i > 0) crumb.appendChild(document.createTextNode(' / '));
    acc += '/' + part;
    const target = acc;
    if (i === parts.length - 1) {
      const span = document.createElement('span');
      span.className = 'current';
      span.textContent = part;
      crumb.appendChild(span);
    } else {
      const a = document.createElement('a');
      a.href = '#';
      a.textContent = part;
      a.addEventListener('click', e => { e.preventDefault(); navigate(target); });
      crumb.appendChild(a);
    }
  });
}

function showError(msg) {
  const listEl = document.getElementById('list');
  listEl.innerHTML = '<li class="status error"></li>';
  listEl.firstChild.textContent = msg;
}

init();
