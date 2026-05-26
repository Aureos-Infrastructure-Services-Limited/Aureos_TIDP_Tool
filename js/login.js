// =====================================================================
// Autodesk login (OAuth2 Authorization Code + PKCE)
// =====================================================================
// Ported from ACC_TIDP_File_Uploader. PKCE replaces the client secret with a
// per-flow verifier/challenge pair, so apsClientId is safe to ship in-browser.
// On success: userAccessToken / userRefreshToken / userDetails / userID are set
// and loginReady resolves (app.js awaits it before any ACC call).
// =====================================================================

let userAccessToken;
let userRefreshToken;
let userDetails;
let userID;
let toolURL;

// Resolves once login + user details (incl. userID in sessionStorage) are ready.
let resolveLoginReady;
const loginReady = new Promise(resolve => { resolveLoginReady = resolve; });

document.addEventListener('DOMContentLoaded', async () => {
  toolURL = window.location.href.split('?')[0];
  const info = document.getElementById('appInfo');
  if (info) info.textContent = `${CONFIG.app.name} ${CONFIG.app.version}`;
  try {
    await checkLogin();
  } finally {
    resolveLoginReady();
  }
});

function signOut() {
  localStorage.setItem('user_refresh_token', 'blank');
  signin();
}
// Declared as a function (not const) so the inline onclick="logout()" in
// index.html can resolve it on the global object.
function logout() { signOut(); }

async function getUserDetailsFill() {
  await getUserDetails();
  userID = userDetails.sub;
  sessionStorage.setItem('userID', userID);
  setUserInfo(userDetails);

  const profileMenu = document.getElementById('profileMenu');
  const dropdown = document.getElementById('dropdown');
  if (profileMenu && dropdown) {
    profileMenu.addEventListener('click', () => dropdown.classList.toggle('active'));
    document.addEventListener('click', e => {
      if (!profileMenu.contains(e.target)) dropdown.classList.remove('active');
    });
  }
}

function setUserInfo(data) {
  const pic = document.getElementById('userPic');
  const name = document.getElementById('userName');
  const email = document.getElementById('userEmail');
  if (pic && data.picture) pic.src = data.picture;
  if (name) name.textContent = data.name;
  if (email) email.textContent = data.email;
}

async function getUserDetails() {
  const resp = await fetch('https://api.userprofile.autodesk.com/userinfo', {
    method: 'GET',
    headers: { 'Content-Type': 'application/json', Authorization: 'Bearer ' + userAccessToken },
  });
  userDetails = await resp.json();
  return userDetails;
}

// ---- PKCE helpers (RFC 7636) ----
function _pkceBase64Url(bytes) {
  let str = '';
  for (let i = 0; i < bytes.length; i++) str += String.fromCharCode(bytes[i]);
  return btoa(str).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
}
function generateCodeVerifier() {
  const bytes = new Uint8Array(64);
  crypto.getRandomValues(bytes);
  return _pkceBase64Url(bytes);
}
async function generateCodeChallenge(verifier) {
  const hash = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(verifier));
  return _pkceBase64Url(new Uint8Array(hash));
}

async function signin() {
  const verifier = generateCodeVerifier();
  const challenge = await generateCodeChallenge(verifier);
  const stateBytes = new Uint8Array(16);
  crypto.getRandomValues(stateBytes);
  const state = _pkceBase64Url(stateBytes);

  sessionStorage.setItem('pkce_verifier', verifier);
  sessionStorage.setItem('oauth_state', state);

  const params = new URLSearchParams({
    response_type: 'code',
    client_id: CONFIG.autodesk.apsClientId,
    redirect_uri: toolURL,
    scope: CONFIG.autodesk.scopes,
    prompt: 'login',
    state,
    code_challenge: challenge,
    code_challenge_method: 'S256',
  });
  window.open(
    'https://developer.api.autodesk.com/authentication/v2/authorize?' + params.toString(),
    '_self'
  );
}

async function checkLogin() {
  const codeParam = getParameterByName('code');
  const stateParam = getParameterByName('state');
  const localRefreshToken = localStorage.getItem('user_refresh_token');

  if (codeParam !== null) {
    const expectedState = sessionStorage.getItem('oauth_state');
    if (!expectedState || stateParam !== expectedState) {
      console.warn('OAuth state mismatch — refusing to redeem code and restarting login.');
      sessionStorage.removeItem('oauth_state');
      sessionStorage.removeItem('pkce_verifier');
      clearUrlParameters();
      await signin();
      return;
    }
    sessionStorage.removeItem('oauth_state');
    await getAuthorisation(codeParam);
  } else if (localRefreshToken && localRefreshToken !== 'blank') {
    await refreshToken();
  } else {
    await signin();
  }
}

function getParameterByName(name, url) {
  if (!url) url = window.location.href;
  name = name.replace(/[\[\]]/g, '\\$&');
  const regex = new RegExp('[?&]' + name + '(=([^&#]*)|&|#|$)');
  const results = regex.exec(url);
  if (!results) return null;
  if (!results[2]) return '';
  return decodeURIComponent(results[2].replace(/\+/g, ' '));
}

function clearUrlParameters() {
  const cleanUrl = window.location.protocol + '//' + window.location.host + window.location.pathname;
  window.history.replaceState({ path: cleanUrl }, '', cleanUrl);
}

async function getAuthorisation(code) {
  const verifier = sessionStorage.getItem('pkce_verifier');
  if (!verifier) {
    console.error('PKCE verifier missing — restarting login.');
    await signin();
    return;
  }
  const bodyData = {
    grant_type: 'authorization_code',
    code,
    redirect_uri: toolURL,
    client_id: CONFIG.autodesk.apsClientId,
    code_verifier: verifier,
  };
  const formBody = Object.keys(bodyData)
    .map(k => `${encodeURIComponent(k)}=${encodeURIComponent(bodyData[k])}`)
    .join('&');

  const resp = await fetch('https://developer.api.autodesk.com/authentication/v2/token', {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: formBody,
  });
  if (!resp.ok) {
    console.warn('Auth code exchange failed with HTTP ' + resp.status);
    sessionStorage.removeItem('pkce_verifier');
    localStorage.setItem('user_refresh_token', 'blank');
    clearUrlParameters();
    location.reload();
    return;
  }
  const data = await resp.json();
  userRefreshToken = data.refresh_token;
  localStorage.setItem('user_refresh_token', userRefreshToken);
  userAccessToken = data.access_token;
  sessionStorage.removeItem('pkce_verifier');
  clearUrlParameters();
  await getUserDetailsFill();
}

async function refreshToken() {
  const localRefreshToken = localStorage.getItem('user_refresh_token');
  const bodyData = {
    grant_type: 'refresh_token',
    refresh_token: localRefreshToken,
    client_id: CONFIG.autodesk.apsClientId,
    redirect_uri: toolURL,
  };
  const formBody = Object.keys(bodyData)
    .map(k => `${encodeURIComponent(k)}=${encodeURIComponent(bodyData[k])}`)
    .join('&');

  const resp = await fetch('https://developer.api.autodesk.com/authentication/v2/token', {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: formBody,
  });
  if (!resp.ok) {
    console.warn('Token refresh failed with HTTP ' + resp.status + ' — forcing fresh login.');
    localStorage.setItem('user_refresh_token', 'blank');
    clearUrlParameters();
    location.reload();
    return;
  }
  const data = await resp.json();
  localStorage.setItem('user_refresh_token', data.refresh_token);
  userRefreshToken = data.refresh_token;
  userAccessToken = data.access_token;
  await getUserDetailsFill();
}
