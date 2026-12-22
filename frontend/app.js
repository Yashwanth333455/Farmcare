'use strict';

const API_BASE = location.protocol.startsWith('http') && location.port !== '8080' ? '' : 'http://127.0.0.1:8000';
const $ = s => document.querySelector(s);
const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

const store = {
  read(key) {
    try { return JSON.parse(localStorage.getItem('farmcare:' + key)); } catch { return null; }
  },
  write(key, value) {
    try { localStorage.setItem('farmcare:' + key, JSON.stringify(value)); return true; } catch { return false; }
  },
  remove(key) {
    try { localStorage.removeItem('farmcare:' + key); } catch {}
  }
};

const storedAuth = store.read('auth');
let inMemoryToken = null;
let auth = storedAuth?.user ? { user: storedAuth.user, hasSession: true } : { user: null, hasSession: false };
store.remove('farm');
store.remove('carePlan');
function isSignedIn() {
  return Boolean(auth?.user && (auth?.hasSession || inMemoryToken));
}
function currentUserId() {
  return isSignedIn() && auth?.user?.user_id ? auth.user.user_id : null;
}
let farm = currentUserId() ? store.read(`farm:${currentUserId()}`) : null;
let carePlan = currentUserId() ? store.read(`carePlan:${currentUserId()}`) : null;
let draft = {};
let step = 0;
let storageOK = true;
let authTab = 'clerk'; // 'clerk' | 'password' | 'gmail' | 'totp'
let pendingTotpIdentity = null;
let clerkInstance = null;
let clerkConfig = null;
let clerkPendingLocation = false;
let lastAuthError = null;
let clerkSyncInFlight = null;
let clerkBooting = true;
let renderSeq = 0;

const screen = $('#screen');
const titles = ['Farmer details', 'Farming information', 'Crop information', 'Crop care information'];
const topics = ['Yellowing leaves', 'Wilting', 'Leaf drop', 'Brittle leaves', 'Aphids', 'Whiteflies', 'Spider mites', 'Fungus gnats'];
const tasks = [
  'Check topsoil moisture before watering',
  'Inspect leaf undersides for pests (aphids, whiteflies, mites)',
  'Check drainage holes / field runoff channels',
  'Record crop growth stage and prune dead/yellow leaves'
];
const pages = {
  crop: 'My Crop Information',
  care: 'Crop Care & Remedies',
  maintenance: 'Maintenance',
  reminders: 'Reminders & Schedule'
};

async function api(path, options = {}) {
  const headers = { ...(options.headers || {}) };
  if (!(options.body instanceof FormData) && options.body && !headers['Content-Type']) {
    headers['Content-Type'] = 'application/json';
  }
  if (inMemoryToken && !headers['Authorization']) {
    headers['Authorization'] = `Bearer ${inMemoryToken}`;
  }
  const res = await fetch(`${API_BASE}${path}`, {
    credentials: API_BASE ? 'include' : 'same-origin',
    ...options,
    headers
  });
  if (!res.ok) {
    let msg = res.status >= 500
      ? 'Server error. Please try again shortly.'
      : `Request failed (${res.status})`;
    try {
      const err = await res.json();
      if (res.status < 500) {
        if (Array.isArray(err.detail)) {
          msg = err.detail.map(d => (d && typeof d.msg === 'string' ? d.msg : '')).filter(Boolean).join('; ') || 'Please check your input and try again.';
        } else if (err.detail && typeof err.detail === 'object') {
          msg = 'Request could not be processed. Please review your input.';
        } else if (typeof err.detail === 'string' && err.detail.trim()) {
          msg = err.detail;
        } else if (typeof err.message === 'string' && err.message.trim()) {
          msg = err.message;
        }
      }
    } catch {}
    throw new Error(msg);
  }
  const ct = res.headers.get('content-type') || '';
  if (ct.includes('application/json')) return res.json();
  return res;
}

function saveAuth(newAuth) {
  const prevUid = currentUserId();
  inMemoryToken = newAuth?.token || null;
  const userObj = newAuth?.user || null;
  auth = userObj ? { user: userObj, hasSession: true } : { user: null, hasSession: false };
  // Never persist raw session tokens in localStorage; backend uses HttpOnly cookie
  storageOK = store.write('auth', auth);
  const nextUid = currentUserId();
  if (!nextUid) {
    farm = null;
    carePlan = null;
    draft = {};
    store.remove('farm');
    store.remove('carePlan');
  } else if (nextUid !== prevUid) {
    farm = store.read(`farm:${nextUid}`);
    carePlan = store.read(`carePlan:${nextUid}`);
  }
  updateHeaderState();
}

async function syncSessionFromCookie() {
  if (!auth?.user || clerkInstance?.user) return;
  try {
    const me = await api('/api/auth/me');
    if (me?.user) {
      saveAuth({ user: me.user, token: inMemoryToken });
    }
  } catch {
    saveAuth({ token: null, user: null });
  }
}

async function serverLogout() {
  try { await api('/api/auth/logout', { method: 'POST' }); } catch {}
  if (clerkInstance?.user) {
    try { await clerkInstance.signOut(); } catch {}
  }
  clerkPendingLocation = false;
  saveAuth({ token: null, user: null });
}

async function restoreUserDashboardState() {
  const uid = currentUserId();
  if (!uid) return;
  farm = store.read(`farm:${uid}`);
  carePlan = store.read(`carePlan:${uid}`);
  if (!farm) {
    try {
      const subRes = await api(`/api/reminders/subscriptions?user_id=${encodeURIComponent(uid)}`);
      const subs = subRes?.subscriptions || [];
      if (subs.length) {
        const latest = subs[subs.length - 1];
        farm = {
          name: auth.user.name || 'Farmer',
          location: latest.location || auth.user.location?.raw_input || '',
          crop: latest.plant_or_crop || '',
          date: latest.sowing_date || todayISO(),
          stage: 'Vegetative growth',
          area: '1',
          water: 'Rainfed + manual irrigation',
          last_watered_date: latest.last_watered_date || '',
          last_fertilized_date: latest.last_fertilized_date || '',
          last_pruned_date: latest.last_pruned_date || '',
          current_soil_moisture_pct: latest.current_soil_moisture_pct ?? '',
          observed_health_notes: latest.observed_health_notes || '',
          observed_pest: latest.observed_pest || '',
          subscription_id: latest.subscription_id || null,
          remind: true
        };
        persistFarm();
      }
    } catch {}
  }
  if (farm && (!carePlan || !Array.isArray(carePlan.maintenance_checklist))) {
    try { await refreshCarePlan(); } catch {}
  }
  updateHeaderState();
}

async function initClerk() {
  clerkBooting = true;
  const isSsoCallback =
    location.pathname.includes('sso-callback') ||
    location.hash.includes('sso-callback') ||
    location.search.includes('__clerk_status') ||
    location.search.includes('__clerk_created_session');

  if (isSsoCallback) {
    $('#landing').hidden = true;
    screen.hidden = false;
    panel('Completing Sign-In...', '<p class="note">Finalizing your Clerk login and redirecting to your FarmCare account...</p>');
  }

  try {
    clerkConfig = await api('/api/auth/clerk/config');
    if (!clerkConfig?.enabled || !clerkConfig.publishable_key || !clerkConfig.frontend_api) return;

    await new Promise((resolve, reject) => {
      if (window.Clerk) return resolve();
      const s = document.createElement('script');
      s.async = true;
      s.crossOrigin = 'anonymous';
      s.dataset.clerkPublishableKey = clerkConfig.publishable_key;
      s.src = `${clerkConfig.frontend_api}/npm/@clerk/clerk-js@5/dist/clerk.browser.js`;
      s.onload = resolve;
      s.onerror = () => {
        const fb = document.createElement('script');
        fb.async = true;
        fb.crossOrigin = 'anonymous';
        fb.dataset.clerkPublishableKey = clerkConfig.publishable_key;
        fb.src = `${clerkConfig.frontend_api}/npm/@clerk/clerk-js@latest/dist/clerk.browser.js`;
        fb.onload = resolve;
        fb.onerror = () => reject(new Error('Could not load Clerk SDK'));
        document.head.appendChild(fb);
      };
      document.head.appendChild(s);
    });

    if (window.Clerk) {
      const acctUrl = `${location.origin}/#account`;
      await window.Clerk.load({
        signInUrl: `${location.origin}/login`,
        signUpUrl: `${location.origin}/register`,
        signInForceRedirectUrl: acctUrl,
        signUpForceRedirectUrl: acctUrl,
        signInFallbackRedirectUrl: acctUrl,
        signUpFallbackRedirectUrl: acctUrl,
        afterSignInUrl: acctUrl,
        afterSignUpUrl: acctUrl
      });
      clerkInstance = window.Clerk;

      if (isSsoCallback && (!clerkInstance.user || !clerkInstance.session)) {
        try {
          await clerkInstance.handleRedirectCallback({
            afterSignInUrl: acctUrl,
            afterSignUpUrl: acctUrl,
            redirectUrl: acctUrl
          });
        } catch (cbErr) {
          lastAuthError = cbErr?.errors?.[0]?.longMessage || cbErr?.message || 'OAuth callback could not complete.';
        }
      }

      if (clerkInstance.user && clerkInstance.session) {
        const res = await syncClerkUserWithBackend();
        if (window.location.search.includes('__clerk') || location.pathname !== '/') {
          const targetHash = res?.status === 'ok'
            ? (['', '#login', '#register', '#forgot'].includes(location.hash) || location.pathname.includes('sso-callback') ? '#account' : location.hash)
            : (res?.status === 'location_required' ? '#login' : (location.hash || '#account'));
          history.replaceState(null, '', '/' + targetHash);
        } else if (res?.status === 'ok' && (!location.hash || ['#login', '#register', '#forgot'].includes(location.hash))) {
          location.hash = 'account';
        } else if (res?.status === 'location_required') {
          location.hash = 'login';
        }
      } else {
        if (isSsoCallback) {
          history.replaceState(null, '', '/#login');
        }
        if (!clerkInstance.user && auth?.user?.auth_provider === 'clerk_gmail') {
          saveAuth({ token: null, user: null });
        }
      }

      clerkInstance.addListener(async ({ user, session }) => {
        if (clerkBooting) return;
        if (user && session && (!isSignedIn() || auth?.user?.user_id !== user.id)) {
          const res = await syncClerkUserWithBackend();
          if (res?.status === 'ok') {
            history.replaceState(null, '', '/#account');
          } else if (res?.status === 'location_required') {
            history.replaceState(null, '', '/#login');
          }
          render();
        } else if (!user && isSignedIn() && auth?.user?.auth_provider === 'clerk_gmail') {
          await serverLogout();
          render();
        }
      });
    }
  } catch (err) {
    console.warn('Clerk SDK fallback mode:', err.message);
    if (authTab === 'clerk') authTab = 'password';
  } finally {
    clerkBooting = false;
  }
}

async function syncClerkUserWithBackend(extraLoc = null) {
  if (!clerkInstance?.session || !clerkInstance?.user) return null;
  if (clerkSyncInFlight && !extraLoc) return clerkSyncInFlight;

  const run = async () => {
    lastAuthError = null;
    try {
      const jwtToken = await clerkInstance.session.getToken();
      if (!jwtToken) {
        lastAuthError = 'Unable to obtain Clerk session token.';
        return { status: 'error', message: lastAuthError };
      }

      const u = clerkInstance.user;
      const pendingLoc = extraLoc || store.read('pendingLoc') || {};
      const unsafeLoc = u.unsafeMetadata?.location || null;

      const res = await fetch(`${API_BASE}/api/auth/clerk/sync`, {
        method: 'POST',
        credentials: API_BASE ? 'include' : 'same-origin',
        headers: {
          'Content-Type': 'application/json',
          'Authorization': `Bearer ${jwtToken}`
        },
        body: JSON.stringify({
          email: u.primaryEmailAddress?.emailAddress || null,
          name: u.fullName || u.firstName || null,
          totp_enabled: Boolean(u.totpEnabled || u.twoFactorEnabled),
          location: pendingLoc.location || unsafeLoc || null,
          latitude: pendingLoc.latitude ?? null,
          longitude: pendingLoc.longitude ?? null
        })
      });
      const data = await res.json();
      if (!res.ok) {
        lastAuthError = data?.detail || data?.message || `Sync failed (${res.status})`;
        return { status: 'error', message: lastAuthError };
      }
      if (data.status === 'location_required' || data.needs_location_prompt) {
        clerkPendingLocation = true;
        return data;
      }
      if (data.status === 'ok' && data.user) {
        clerkPendingLocation = false;
        store.remove('pendingLoc');
        saveAuth({ token: data.access_token, user: data.user });
        await restoreUserDashboardState();
        draft.name = data.user.name;
        draft.location = data.user.location.raw_input || `${data.user.location.subregion}, ${data.user.location.country}`;
        if (extraLoc) {
          try {
            await u.update({
              unsafeMetadata: {
                ...(u.unsafeMetadata || {}),
                location: draft.location,
                country: data.user.location.country,
                subregion: data.user.location.subregion
              }
            });
          } catch {}
        }
        return data;
      }
      lastAuthError = data.message || 'Failed to sync Clerk login with FarmCare backend.';
      return data;
    } catch (err) {
      lastAuthError = err?.message || 'Network error while syncing Clerk session.';
      return { status: 'error', message: lastAuthError };
    }
  };

  if (!extraLoc) {
    clerkSyncInFlight = run().finally(() => { clerkSyncInFlight = null; });
    return clerkSyncInFlight;
  }
  return run();
}

function persistFarm() {
  const uid = currentUserId();
  if (!uid) return;
  storageOK = store.write(`farm:${uid}`, farm);
}

function persistPlan(plan) {
  carePlan = plan;
  const uid = currentUserId();
  if (!uid) return;
  storageOK = store.write(`carePlan:${uid}`, plan);
}

function updateHeaderState() {
  const signedIn = isSignedIn();
  const pill = $('#loc-pill');
  const loc = signedIn ? (auth?.user?.location || carePlan?.location) : null;
  if (loc?.resolved && loc?.country) {
    pill.hidden = false;
    pill.textContent = `${loc.country}${loc.subregion && loc.subregion !== loc.country ? ' • ' + loc.subregion : ''}`;
  } else {
    pill.hidden = true;
  }
  $('#mycrop').hidden = !(signedIn && farm);
  $('#account').href = signedIn ? '#account' : '#login';
  $('#account span:last-child').textContent = signedIn ? (auth.user.name.split(' ')[0] || 'Account') : 'Login';
}

const ALLOWED_ICONS = new Set(['arrow-right', 'calendar-days', 'sprout', 'user-round']);

function icons() {
  document.querySelectorAll('[data-icon]').forEach(el => {
    const iconName = String(el.dataset.icon || '').trim();
    if (!ALLOWED_ICONS.has(iconName)) return;
    el.classList.add('icon');
    el.style.setProperty('--icon', `url("/icons/${iconName}.svg")`);
    el.setAttribute('aria-hidden', 'true');
  });
}

function field(label, key, attrs = '', value = '') {
  return `<label class="field">${esc(label)}<input name="${esc(key)}" value="${esc(value)}" ${attrs}></label>`;
}

function select(label, key, options, currentVal = '') {
  const val = currentVal || draft[key] || '';
  return `<label class="field">${esc(label)}<select name="${esc(key)}" required><option value="">Choose an option</option>${options.map(x => `<option value="${esc(x)}" ${val === x ? 'selected' : ''}>${esc(x)}</option>`).join('')}</select></label>`;
}

function check(label, name, value, checked = false) {
  return `<label class="choice"><input type="checkbox" name="${esc(name)}" value="${esc(value)}" ${checked ? 'checked' : ''}>${esc(label)}</label>`;
}

function panel(title, body, top = '') {
  screen.innerHTML = `<article class="panel">${top}<h1 class="title" tabindex="-1">${esc(title)}</h1>${body}</article>`;
}

function focusTitle() {
  const heading = screen.querySelector('h1');
  heading?.focus({ preventScroll: true });
  window.scrollTo({ top: 0, behavior: 'instant' });
}

function todayISO() {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}

function locationBlock(initialValue = '', required = true) {
  return `
    <div class="loc-row">
      ${field('Enter District, State, or Country (or click Detect GPS)', 'location', `${required ? 'required' : ''} maxlength="120" placeholder="e.g. Hyderabad, Telangana, India"`, initialValue)}
      <button type="button" class="secondary" id="gps-btn">Detect GPS</button>
    </div>
    <input type="hidden" name="latitude" value="">
    <input type="hidden" name="longitude" value="">
    <div id="loc-feedback" class="note" hidden></div>
  `;
}

function wireLocationControls(container, onResolved = null) {
  const gpsBtn = container.querySelector('#gps-btn');
  const locInput = container.querySelector('input[name="location"]');
  const latInput = container.querySelector('input[name="latitude"]');
  const lonInput = container.querySelector('input[name="longitude"]');
  const fb = container.querySelector('#loc-feedback');

  async function resolvePreview(payload, fromGps = false) {
    try {
      const res = await api('/api/location/resolve', { method: 'POST', body: JSON.stringify(payload) });
      fb.hidden = false;
      if (res.resolved) {
        if (fromGps && locInput && (res.exact_location || res.raw_input)) {
          locInput.value = res.exact_location || res.raw_input;
        } else if (locInput && !locInput.value.trim() && res.subregion) {
          locInput.value = `${res.subregion}, ${res.country}`;
        }
        const dsLabel = (res.matched_dataset_regions && res.matched_dataset_regions.length)
          ? res.matched_dataset_regions.join(' / ') + ' Dataset'
          : (res.is_indian_subcontinent ? 'Indian Subcontinent Dataset' : 'Comparison Region');
        const details = [
          res.exact_location ? `Exact Location: ${res.exact_location}` : null,
          res.district ? `District: ${res.district}` : null,
          res.state ? `State: ${res.state}` : null,
          `Country: ${res.country}`,
          `Dataset: ${dsLabel}`
        ].filter(Boolean).join(' | ');
        fb.className = 'success-box';
        fb.textContent = details;
        if (onResolved) onResolved(res, payload);
      } else {
        fb.className = 'note';
        fb.textContent = res.prompt_message || 'Enter your district, state, or country.';
      }
    } catch (err) {
      fb.hidden = false;
      fb.className = 'error-box';
      fb.textContent = err.message;
    }
  }

  if (locInput) {
    let timer = null;
    locInput.addEventListener('input', () => {
      latInput.value = '';
      lonInput.value = '';
      clearTimeout(timer);
      const val = locInput.value.trim();
      if (val.length >= 3) {
        timer = setTimeout(() => resolvePreview({ location: val }, false), 350);
      } else {
        fb.hidden = true;
      }
    });
  }

  if (gpsBtn) {
    gpsBtn.onclick = () => {
      if (!navigator.geolocation) {
        fb.hidden = false;
        fb.className = 'error-box';
        fb.textContent = 'Browser geolocation unavailable. Please type your district, state, and country.';
        return;
      }
      fb.hidden = false;
      fb.className = 'note';
      fb.textContent = 'Detecting exact GPS location (district & state)...';
      navigator.geolocation.getCurrentPosition(
        pos => {
          const lat = Number(pos.coords.latitude.toFixed(5));
          const lon = Number(pos.coords.longitude.toFixed(5));
          latInput.value = String(lat);
          lonInput.value = String(lon);
          resolvePreview({ latitude: lat, longitude: lon }, true);
        },
        err => {
          fb.hidden = false;
          fb.className = 'error-box';
          fb.textContent = `GPS permission denied or unavailable (${err.message}). Type your district, state, and country manually.`;
        },
        { enableHighAccuracy: true, timeout: 10000 }
      );
    };
  }
}

function buildCarePlanPayload(farmObj, overrides = {}) {
  const cropName = farmObj.crop === 'Other' ? farmObj.other : farmObj.crop;
  const concerns = farmObj.concerns || [];
  const healthNotesList = ['Yellowing leaves', 'Wilting', 'Leaf drop', 'Brittle leaves'];
  const pestList = ['Aphids', 'Whiteflies', 'Spider mites', 'Fungus gnats'];

  const obsHealth = overrides.observed_health_notes ?? concerns.find(c => healthNotesList.includes(c)) ?? null;
  const obsPest = overrides.observed_pest ?? concerns.find(c => pestList.includes(c)) ?? null;
  const rawMoist = overrides.current_soil_moisture_pct ?? farmObj.current_soil_moisture_pct;
  const parsedMoist = (rawMoist !== undefined && rawMoist !== null && String(rawMoist).trim() !== '' && !Number.isNaN(Number(rawMoist)))
    ? Number(rawMoist)
    : null;

  return {
    plant_or_crop: (cropName || '').trim(),
    location: (farmObj.location || auth?.user?.location?.raw_input || '').trim() || null,
    country: auth?.user?.location?.country || null,
    region: auth?.user?.location?.subregion || null,
    sowing_date: farmObj.date || null,
    last_watered_date: farmObj.last_watered_date || null,
    last_fertilized_date: farmObj.last_fertilized_date || null,
    last_pruned_date: farmObj.last_pruned_date || null,
    reference_date: todayISO(),
    current_soil_moisture_pct: parsedMoist,
    observed_health_notes: obsHealth || null,
    observed_pest: obsPest || null,
    pest_severity: overrides.pest_severity || (obsPest ? 'Moderate' : null),
    crop_disease_status: overrides.crop_disease_status || farmObj.crop_disease_status || null
  };
}

async function refreshCarePlan(overrides = {}) {
  if (!farm) return null;
  const payload = buildCarePlanPayload(farm, overrides);
  const plan = await api('/api/care-plan', { method: 'POST', body: JSON.stringify(payload) });
  if (plan.status === 'ok') {
    persistPlan(plan);
    updateHeaderState();
  }
  return plan;
}

async function downloadReport(kind) {
  if (!farm) return;
  const payload = buildCarePlanPayload(farm);
  const res = await api(`/api/export/${kind}`, { method: 'POST', body: JSON.stringify(payload) });
  const blob = await res.blob();
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  const cd = res.headers.get('content-disposition') || '';
  const match = cd.match(/filename="?([^"]+)"?/i);
  a.href = url;
  a.download = match ? match[1] : `farmcare_report.${kind === 'excel' ? 'xlsx' : 'pdf'}`;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}

// --- 4-Step Questionnaire Wizard ---
async function wizard() {
  const today = todayISO();
  if (!draft.name && auth?.user?.name) draft.name = auth.user.name;
  if (!draft.location && auth?.user?.location?.raw_input) draft.location = auth.user.location.raw_input;

  let regionalCrops = ['Rice', 'Wheat', 'Maize', 'Cotton', 'Sugarcane', 'Groundnuts', 'Tomato', 'Chilli', 'Mango', 'Banana', 'Tulsi (Holy Basil)', 'Money Plant (Pothos)', 'Aloe Vera'];
  if (step === 2 && (draft.location || auth?.user?.location?.country)) {
    try {
      const qLoc = encodeURIComponent(draft.location || auth.user.location.country);
      const locData = await api(`/api/plants/by-location?location=${qLoc}`);
      if (locData.status === 'ok') {
        const filtered = (locData.indian_subcontinent_filtered_crops || []).map(c => c.crop_name);
        const sensor = locData.smart_farm_sensor_crops_in_region || [];
        const combined = [...new Set([...filtered, ...sensor, ...regionalCrops])];
        if (combined.length) regionalCrops = combined;
      }
    } catch {}
  }

  const fields = [
    () => field('What is your name?', 'name', 'required maxlength="80" autocomplete="name"', draft.name) +
          locationBlock(draft.location || '', true),
    () => select('What type of farming do you practice?', 'type', ['Conventional', 'Organic', 'Natural', 'Mixed', 'Home / Balcony Garden', 'Other']) +
          field('What is your approximate farming area (acres)?', 'area', 'type="number" required min="0.001" step="any"', draft.area || '1') +
          select('Is your farming irrigated or rain-fed?', 'water', ['Irrigated', 'Rain-fed', 'Both']),
    () => select('Which crop or plant are you growing? (Filtered for your location)', 'crop', [...regionalCrops, 'Other']) +
          `<div id="manual">${field('Enter your crop or plant name (e.g. Monstera, Hibiscus, Turmeric)', 'other', 'maxlength="70"', draft.other)}</div>` +
          field('Crop variety (if known)', 'variety', 'maxlength="80"', draft.variety) +
          field('When did you plant or sow the crop?', 'date', `type="date" required max="${today}"`, draft.date || today) +
          select('What is the current growth stage?', 'stage', ['Germination', 'Seedling', 'Vegetative growth', 'Flowering', 'Fruiting or grain filling', 'Ready for harvest', 'Perennial / Indoor']),
    () => `<fieldset><legend>Observed symptoms or pests (for tailored Excel DB remedies):</legend>${topics.map(t => check(t, 'concern', t, draft.concerns?.includes(t))).join('')}</fieldset>` +
          field('Current soil moisture % (optional, triggers immediate irrigation alert if low)', 'current_soil_moisture_pct', 'type="number" min="0" max="100" step="0.1"', draft.current_soil_moisture_pct) +
          field('Other crop problems (optional)', 'problem', 'maxlength="250"', draft.problem) +
          check('Save to Excel reminder tracker & generate timely notifications', 'remind', 'yes', draft.remind !== false)
  ];

  panel(
    titles[step],
    `<form id="wizard">${fields[step]()}<div id="wizard-err" class="error-box" hidden></div><div class="actions">${step ? '<button type="button" class="secondary" id="back">Back</button>' : ''}<button class="primary" id="wizard-next">${step === 3 ? 'Generate Care Plan' : 'Next'}</button></div></form>`,
    `<div class="step">Step ${step + 1} of 4</div><progress value="${step + 1}" max="4" aria-label="Questionnaire progress"></progress>`
  );

  const form = $('#wizard');
  if (step === 0) wireLocationControls(form);
  if (step === 2) {
    const toggle = () => {
      const show = form.elements.crop.value === 'Other';
      $('#manual').hidden = !show;
      form.elements.other.disabled = !show;
      form.elements.other.required = show;
    };
    form.elements.crop.onchange = toggle;
    toggle();
  }

  function collect() {
    const data = new FormData(form);
    for (const [k, v] of data) {
      if (!['concern', 'remind'].includes(k)) draft[k] = String(v).trim();
    }
    if (step === 3) {
      draft.concerns = data.getAll('concern');
      draft.remind = data.has('remind');
    }
  }

  if (step) {
    $('#back').onclick = () => { collect(); step--; wizard(); focusTitle(); };
  }

  form.onsubmit = async e => {
    e.preventDefault();
    collect();
    if (step < 3) {
      step++;
      await wizard();
      focusTitle();
      return;
    }

    const errBox = $('#wizard-err');
    const btn = $('#wizard-next');
    btn.disabled = true;
    btn.textContent = 'Generating from Excel DB...';
    errBox.hidden = true;

    try {
      farm = { ...farm, ...draft };
      persistFarm();
      const plan = await refreshCarePlan();
      if (plan?.status === 'location_required') {
        errBox.hidden = false;
        errBox.textContent = plan.location?.prompt_message || 'Location is required.';
        btn.disabled = false;
        btn.textContent = 'Generate Care Plan';
        return;
      }

      if (farm.remind || currentUserId()) {
        try {
          const cropName = farm.crop === 'Other' ? farm.other : farm.crop;
          const subRes = await api('/api/reminders/subscriptions', {
            method: 'POST',
            body: JSON.stringify({
              user_id: auth?.user?.user_id || 'default_user',
              plant_or_crop: cropName,
              nickname: `${cropName} (${farm.location})`,
              location: farm.location,
              sowing_date: farm.date || null,
              current_soil_moisture_pct: farm.current_soil_moisture_pct ? Number(farm.current_soil_moisture_pct) : null
            })
          });
          farm.subscription_id = subRes.subscription.subscription_id;
          persistFarm();
        } catch {}
      }
      location.hash = 'crop';
    } catch (err) {
      errBox.hidden = false;
      errBox.textContent = err.message;
      btn.disabled = false;
      btn.textContent = 'Generate Care Plan';
    }
  };
}

// --- Authentication (Password, Gmail, Google Authenticator 2FA + Location Logic) ---
async function account(route) {
  const signedIn = isSignedIn();

  if (route === 'account' && signedIn) {
    const u = auth.user;
    panel(
      'Farmer Account',
      `<div class="stack">
        <div class="row">
          <a class="btn primary" href="${farm ? '#crop' : '#start'}">${farm ? 'Go to My Crop Dashboard' : 'Start Crop Setup'}</a>
          <a class="btn secondary" href="#home">Home Page</a>
          <button type="button" class="secondary" id="logout-btn">Log out</button>
        </div>
        <dl>
          <div><dt>Name</dt><dd>${esc(u.name)}</dd></div>
          <div><dt>Identity</dt><dd>${esc(u.identity)} (${esc(u.auth_provider)})</dd></div>
          <div><dt>Country &amp; Region</dt><dd>${esc(u.location.country)} — ${esc(u.location.subregion)}</dd></div>
        </dl>

        <article class="card">
          <h3>Update Location</h3>
          <form id="loc-update-form">
            ${locationBlock(u.location.raw_input || '', true)}
            <div id="loc-upd-msg" hidden></div>
            <button class="primary">Update Location &amp; Refresh Crops</button>
          </form>
        </article>
      </div>`
    );

    const locForm = $('#loc-update-form');
    wireLocationControls(locForm);
    locForm.onsubmit = async e => {
      e.preventDefault();
      const fd = new FormData(locForm);
      const msg = $('#loc-upd-msg');
      try {
        const res = await api('/api/auth/location', {
          method: 'POST',
          body: JSON.stringify({
            location: fd.get('location') || null,
            latitude: fd.get('latitude') ? Number(fd.get('latitude')) : null,
            longitude: fd.get('longitude') ? Number(fd.get('longitude')) : null
          })
        });
        if (res.user) {
          saveAuth({ ...auth, user: res.user });
          msg.hidden = false;
          msg.className = 'success-box';
          msg.textContent = res.message;
        }
      } catch (err) {
        msg.hidden = false;
        msg.className = 'error-box';
        msg.textContent = err.message;
      }
    };

    $('#logout-btn').onclick = async () => {
      await serverLogout();
      location.hash = 'home';
    };
    return;
  }

  // If Clerk signed the user in (e.g. via Gmail or Authenticator), prompt for location if not yet stored
  if (clerkInstance?.user && clerkPendingLocation) {
    const cu = clerkInstance.user;
    panel(
      'Set Your Farm Location',
      `<p class="note">Signed in via Clerk as <strong>${esc(cu.primaryEmailAddress?.emailAddress || cu.fullName || 'Farmer')}</strong>. Please provide your location so we can filter crops for your country.</p>
       <form id="clerk-loc-form">
         ${locationBlock(draft.location || '', true)}
         <div id="clerk-loc-msg" hidden></div>
         <div class="row">
           <button class="primary">Save Location &amp; Continue</button>
           <button type="button" class="secondary" id="clerk-signout-btn">Sign out</button>
         </div>
       </form>`
    );
    const clf = $('#clerk-loc-form');
    wireLocationControls(clf);
    $('#clerk-signout-btn').onclick = async () => {
      await serverLogout();
      location.hash = 'login';
    };
    clf.onsubmit = async e => {
      e.preventDefault();
      const fd = new FormData(clf);
      const locData = {
        location: (fd.get('location') || '').toString().trim() || null,
        latitude: fd.get('latitude') ? Number(fd.get('latitude')) : null,
        longitude: fd.get('longitude') ? Number(fd.get('longitude')) : null
      };
      const res = await syncClerkUserWithBackend(locData);
      const msg = $('#clerk-loc-msg');
      if (res?.status === 'ok') {
        history.replaceState(null, '', '/#account');
        return account('account');
      } else {
        msg.hidden = false;
        msg.className = 'error-box';
        msg.textContent = res?.message || 'Could not resolve location.';
      }
    };
    return;
  }

  // Never mount Clerk SignIn/SignUp if Clerk user is already signed in
  if (clerkInstance?.user) {
    const syncRes = await syncClerkUserWithBackend();
    if (syncRes?.status === 'ok') {
      history.replaceState(null, '', '/#account');
      return account('account');
    }
    if (syncRes?.status === 'location_required') {
      clerkPendingLocation = true;
      return account(route);
    }
    panel(
      'Account Sync Issue',
      `<div class="stack">
         <div class="error-box">${esc(lastAuthError || syncRes?.message || 'Could not complete Clerk login sync.')}</div>
         <div class="row">
           <button type="button" class="primary" id="retry-sync-btn">Retry Sync</button>
           <button type="button" class="secondary" id="clerk-reset-btn">Sign Out &amp; Retry</button>
         </div>
       </div>`
    );
    $('#retry-sync-btn').onclick = () => render();
    $('#clerk-reset-btn').onclick = async () => {
      await serverLogout();
      render();
    };
    return;
  }

  const reg = route === 'register';
  const reset = route === 'forgot';

  if (reset) {
    panel(
      'Forgot password?',
      `<p class="note">If you signed up with Clerk, Gmail, or Google Authenticator, you can log in directly using those tabs.</p>
       <a class="btn primary" href="#login">Back to login</a>`
    );
    return;
  }

  const clerkAvailable = Boolean(clerkInstance && clerkConfig?.enabled);
  if (!clerkAvailable && authTab === 'clerk') authTab = 'password';

  if (authTab === 'clerk' && clerkAvailable) {
    const savedPending = store.read('pendingLoc') || {};
    const authPath = reg ? '/register' : '/login';
    if (!location.pathname.startsWith(authPath)) {
      history.replaceState(null, '', authPath);
    }
    panel(
      reg ? 'Sign Up with Clerk' : 'Login with Clerk',
      `<div class="stack">
         <form id="pre-clerk-loc" class="note">
           ${locationBlock(savedPending.location || draft.location || '', false)}
         </form>
         ${lastAuthError ? `<div class="error-box">${esc(lastAuthError)}</div>` : ''}
         <div id="clerk-mount"></div>
       </div>
       <p class="actions" style="margin-top:16px">
         ${reg ? '<a class="link" href="#login">Already have an account? Login</a>' : '<a class="link" href="#register">Create Account</a>'}
         <button type="button" class="link" id="fallback-auth-link" style="background:none;padding:0;color:var(--green)">Use Email / Quick Gmail instead</button>
       </p>`
    );

    const preLoc = $('#pre-clerk-loc');
    const savePendingLoc = () => {
      const fd = new FormData(preLoc);
      store.write('pendingLoc', {
        location: (fd.get('location') || '').toString().trim() || null,
        latitude: fd.get('latitude') ? Number(fd.get('latitude')) : null,
        longitude: fd.get('longitude') ? Number(fd.get('longitude')) : null
      });
    };
    wireLocationControls(preLoc, savePendingLoc);
    preLoc.addEventListener('input', savePendingLoc);

    if ($('#fallback-auth-link')) {
      $('#fallback-auth-link').onclick = () => {
        lastAuthError = null;
        authTab = 'gmail';
        history.replaceState(null, '', reg ? '/#register' : '/#login');
        account(route);
      };
    }

    const mountEl = $('#clerk-mount');
    const acctUrl = `${location.origin}/#account`;
    if (reg) {
      clerkInstance.mountSignUp(mountEl, {
        routing: 'path',
        path: '/register',
        signInUrl: '/login',
        forceRedirectUrl: acctUrl,
        fallbackRedirectUrl: acctUrl,
        signInForceRedirectUrl: acctUrl,
        signInFallbackRedirectUrl: acctUrl,
        afterSignUpUrl: acctUrl,
        afterSignInUrl: acctUrl
      });
    } else {
      clerkInstance.mountSignIn(mountEl, {
        routing: 'path',
        path: '/login',
        signUpUrl: '/register',
        forceRedirectUrl: acctUrl,
        fallbackRedirectUrl: acctUrl,
        signUpForceRedirectUrl: acctUrl,
        signUpFallbackRedirectUrl: acctUrl,
        afterSignInUrl: acctUrl,
        afterSignUpUrl: acctUrl
      });
    }
    return;
  }

  const tabsHtml = reg
    ? `<div class="auth-tabs">
         <button type="button" class="auth-tab ${authTab === 'password' ? 'active' : ''}" data-tab="password">Email / Mobile Sign Up</button>
         <button type="button" class="auth-tab ${authTab === 'gmail' ? 'active' : ''}" data-tab="gmail">Quick Gmail Sign Up</button>
       </div>`
    : `<div class="auth-tabs">
         <button type="button" class="auth-tab ${authTab === 'password' ? 'active' : ''}" data-tab="password">Password Login</button>
         <button type="button" class="auth-tab ${authTab === 'gmail' ? 'active' : ''}" data-tab="gmail">Quick Gmail</button>
         <button type="button" class="auth-tab ${authTab === 'totp' ? 'active' : ''}" data-tab="totp">Google Authenticator</button>
       </div>`;

  let formBody = '';
  if (reg) {
    formBody = `
      ${field('Farmer name', 'name', 'required maxlength="80" autocomplete="name"')}
      ${authTab === 'gmail'
        ? field('Gmail address (@gmail.com)', 'identity', 'type="email" required maxlength="120" placeholder="farmer@gmail.com"')
        : field('Mobile number or email', 'identity', 'required maxlength="120" autocomplete="username"')}
      ${authTab === 'gmail' ? '' : field('Password (min 6 characters)', 'password', 'type="password" required minlength="6" autocomplete="new-password"')}
      ${locationBlock(draft.location || '', true)}
      ${check('Enable Google Authenticator (2FA) on sign up', 'enable_totp', 'yes', true)}
    `;
  } else if (authTab === 'gmail') {
    formBody = `
      ${field('Gmail address (@gmail.com)', 'identity', 'type="email" required maxlength="120" placeholder="farmer@gmail.com"', pendingTotpIdentity || '')}
      ${field('Name (for new Gmail accounts)', 'name', 'maxlength="80" placeholder="Optional"')}
      ${locationBlock(draft.location || '', false)}
      ${field('Google Authenticator 6-digit code (if 2FA enabled)', 'totp_code', 'pattern="[0-9]{6}" maxlength="6" placeholder="Optional unless 2FA active"')}
    `;
  } else if (authTab === 'totp') {
    formBody = `
      ${field('Account Email / Mobile / Gmail', 'identity', 'required maxlength="120"', pendingTotpIdentity || '')}
      ${field('6-digit Google Authenticator Code', 'totp_code', 'required pattern="[0-9]{6}" maxlength="6" placeholder="123456"')}
      ${locationBlock(draft.location || '', false)}
    `;
  } else {
    formBody = `
      ${field('Mobile number or email', 'identity', 'required maxlength="120" autocomplete="username"', pendingTotpIdentity || '')}
      ${field('Password', 'password', 'type="password" required minlength="6" autocomplete="current-password"')}
      ${locationBlock(draft.location || '', false)}
      <div id="totp-prompt-field" ${pendingTotpIdentity ? '' : 'hidden'}>
        ${field('Google Authenticator 6-digit code', 'totp_code', 'pattern="[0-9]{6}" maxlength="6" placeholder="123456"')}
      </div>
    `;
  }

  panel(
    reg ? 'Create Account (with Location)' : 'Login to FarmCare',
    `${tabsHtml}
     <form id="auth">
       ${formBody}
       <div id="auth-msg" hidden></div>
       <button class="primary" id="auth-submit">${reg ? 'Create Account' : authTab === 'gmail' ? 'Continue with Gmail' : 'Login'}</button>
     </form>
     <p class="actions" style="margin-top:16px">
       ${reg ? '<a class="link" href="#login">Already have an account? Login</a>' : '<a class="link" href="#register">Create Account</a><a class="link" href="#forgot">Forgot Password?</a>'}
     </p>`
  );

  screen.querySelectorAll('.auth-tab').forEach(btn => {
    btn.onclick = () => { authTab = btn.dataset.tab; account(route); };
  });

  const f = $('#auth');
  wireLocationControls(f);

  f.onsubmit = async e => {
    e.preventDefault();
    const fd = new FormData(f);
    const msgBox = $('#auth-msg');
    msgBox.hidden = true;

    const locPayload = {
      location: (fd.get('location') || '').toString().trim() || null,
      latitude: fd.get('latitude') ? Number(fd.get('latitude')) : null,
      longitude: fd.get('longitude') ? Number(fd.get('longitude')) : null
    };

    try {
      let res;
      if (reg && authTab === 'password') {
        res = await api('/api/auth/register', {
          method: 'POST',
          body: JSON.stringify({
            name: fd.get('name'),
            identity: fd.get('identity'),
            password: fd.get('password'),
            auth_provider: 'password',
            enable_google_authenticator: fd.has('enable_totp'),
            ...locPayload
          })
        });
      } else if (authTab === 'gmail') {
        res = await api('/api/auth/gmail', {
          method: 'POST',
          body: JSON.stringify({
            gmail: fd.get('identity'),
            name: fd.get('name') || null,
            totp_code: (fd.get('totp_code') || '').toString().trim() || null,
            ...locPayload
          })
        });
        if (res.status === 'ok' && reg && fd.has('enable_totp') && res.access_token) {
          saveAuth({ token: res.access_token, user: res.user });
          const totp = await api('/api/auth/totp/setup', { method: 'POST' });
          res.totp_setup = totp;
        }
      } else {
        res = await api('/api/auth/login', {
          method: 'POST',
          body: JSON.stringify({
            identity: fd.get('identity'),
            password: fd.get('password') || null,
            totp_code: (fd.get('totp_code') || '').toString().trim() || null,
            ...locPayload
          })
        });
      }

      if (res.requires_totp && res.status !== 'ok') {
        pendingTotpIdentity = String(fd.get('identity') || '');
        const totpBox = $('#totp-prompt-field');
        if (totpBox) totpBox.hidden = false;
        msgBox.hidden = false;
        msgBox.className = 'note';
        msgBox.textContent = res.message;
        return;
      }

      if (res.needs_location_prompt || res.status === 'location_required') {
        msgBox.hidden = false;
        msgBox.className = 'error-box';
        msgBox.textContent = res.message || 'Please enter your location or click Detect GPS.';
        return;
      }

      if (res.status !== 'ok') {
        msgBox.hidden = false;
        msgBox.className = 'error-box';
        msgBox.textContent = res.message;
        return;
      }

      pendingTotpIdentity = null;
      saveAuth({ token: res.access_token, user: res.user });
      await restoreUserDashboardState();
      draft.name = res.user.name;
      draft.location = res.user.location.raw_input || `${res.user.location.subregion}, ${res.user.location.country}`;

      if (res.totp_setup) {
        panel(
          'Account Created — Setup Google Authenticator',
          `<div class="stack">
             <div class="success-box">${esc(res.message)}</div>
             <p>Scan or enter this secret key into <strong>Google Authenticator</strong>:</p>
             <div class="mono-box"><strong>Secret Key:</strong> ${esc(res.totp_setup.formatted_secret)}<br><small>${esc(res.totp_setup.otpauth_uri)}</small></div>
             <a class="btn primary" href="${farm ? '#crop' : '#start'}">Continue to Crop Setup</a>
           </div>`
        );
        focusTitle();
        return;
      }

      location.hash = farm ? 'crop' : 'start';
    } catch (err) {
      msgBox.hidden = false;
      msgBox.className = 'error-box';
      msgBox.textContent = err.message;
    }
  };
}

// --- Connected Dashboard ---
async function dashboard(route) {
  if (!currentUserId() || !farm) {
    location.hash = currentUserId() ? 'start' : 'login';
    return;
  }
  const crop = farm.crop === 'Other' ? farm.other : farm.crop;
  if (!carePlan || carePlan.query_crop !== crop || !Array.isArray(carePlan.maintenance_checklist)) {
    try { await refreshCarePlan(); } catch {}
  }

  let maintenanceLogs = [];
  if (route === 'maintenance') {
    try {
      const uid = encodeURIComponent(auth?.user?.user_id || 'default_user');
      const cParam = encodeURIComponent(crop);
      const logRes = await api(`/api/maintenance/logs?user_id=${uid}&plant_or_crop=${cParam}&limit=50`);
      maintenanceLogs = logRes.logs || [];
    } catch {}
  }

  const loc = carePlan?.location || auth?.user?.location;
  const checklist = carePlan?.maintenance_checklist || [];
  const today = todayISO();
  const todayLogByTask = new Map();
  for (const lg of maintenanceLogs) {
    if (String(lg.completed_date || '') === today) {
      if (lg.task_id && !todayLogByTask.has(lg.task_id)) todayLogByTask.set(lg.task_id, lg);
      if (lg.task_title && !todayLogByTask.has(lg.task_title)) todayLogByTask.set(lg.task_title, lg);
    }
  }
  const notifs = carePlan?.notifications || [];
  const remedies = carePlan?.remedies || [];
  const comparisons = carePlan?.other_countries_comparison || [];
  const calendar = carePlan?.schedule_calendar || [];
  const datasetsFetched = carePlan?.datasets_fetched || [];

  const facts = [
    ['Farmer', farm.name],
    ['Location', `${farm.location}${loc?.country ? ` → ${loc.country} (${loc.subregion})` : ''}`],
    ['Crop (Canonical)', `${crop}${carePlan?.canonical_crop && carePlan.canonical_crop !== crop ? ` (${carePlan.canonical_crop})` : ''}`],
    ['Variety', farm.variety || 'Not specified'],
    ['Planting / Sowing Date', farm.date],
    ['Growth Stage', farm.stage],
    ['Farming Area', `${farm.area} acres`],
    ['Water Source', farm.water]
  ];

  const exportBar = `
    <div class="export-bar">
      <button type="button" class="primary" id="dl-excel">Download Excel Report (.xlsx)</button>
      <button type="button" class="secondary" id="dl-pdf">Download PDF Report (.pdf)</button>
    </div>
  `;

  const renderNotifCards = list => `
    <div class="notif-list">
      ${list.map(n => `
        <div class="notif-item">
          <div class="notif-head">
            <strong>${esc(n.title)}</strong>
            <span><span class="badge badge-${esc(n.priority)}">${esc(n.priority)}</span> <span class="badge badge-INFO">${esc(n.status)}</span></span>
          </div>
          <div>${esc(n.message)}</div>
          <div><strong>Action:</strong> ${esc(n.recommended_action)}</div>
          <small class="muted">Due: ${esc(n.due_date)} (${n.days_until_due}d) | Category: ${esc(n.category)} | Source: ${esc(n.dataset_basis)}</small>
        </div>
      `).join('')}
    </div>
  `;

  const content = {
    crop: () => `
      <div class="stack">
        <article class="card">
          <div class="notif-head">
            <h2>${esc(crop)}</h2>
            ${loc?.country ? `<span class="loc-pill">${esc(loc.country)} • ${esc(loc.subregion)}</span>` : ''}
          </div>
          <dl>${facts.map(([k, v]) => `<div><dt>${k}</dt><dd>${esc(v)}</dd></div>`).join('')}</dl>
          <p style="margin-top:14px"><strong>Excel Datasets Fetched:</strong> ${datasetsFetched.length ? datasetsFetched.map(d => `<span class="badge badge-LOW">${esc(d)}</span>`).join(' ') : 'None matched'}</p>
          ${exportBar}
          <a class="link" href="#edit">Edit crop details</a>
        </article>
      </div>
    `,

    care: () => `
      <div class="stack">
        <article class="card">
          <h3>Check Remedies for Symptoms, Pests, or Crop Disease</h3>
          <form id="remedy-form" style="margin-top:12px">
            <div class="cards">
              ${select('Observed Leaf/Plant Symptom', 'observed_health_notes', ['None', 'Yellowing leaves', 'Wilting', 'Leaf drop', 'Brittle leaves'], farm.observed_health_notes || 'None')}
              ${select('Observed Pest', 'observed_pest', ['None', 'Aphids', 'Whiteflies', 'Spider mites', 'Fungus gnats'], farm.observed_pest || 'None')}
              ${select('Crop Disease Status', 'crop_disease_status', ['None', 'Mild', 'Moderate', 'Severe'], farm.crop_disease_status || 'None')}
              ${field('Current Soil Moisture % (optional)', 'soil_moisture', 'type="number" min="0" max="100" step="0.1"', farm.current_soil_moisture_pct || '')}
            </div>
            <button class="primary">Fetch Remedies &amp; Recalculate Notifications</button>
          </form>
        </article>

        <article class="card">
          <h3>Remedies &amp; IPM Action Plan (From Excel Database)</h3>
          ${remedies.length ? `
            <div class="table-wrap">
              <table>
                <thead><tr><th>Issue</th><th>Severity</th><th>Symptoms</th><th>Organic Remedy</th><th>Chemical / IPM</th><th>Source</th></tr></thead>
                <tbody>
                  ${remedies.map(r => `
                    <tr>
                      <td><strong>${esc(r.issue_name)}</strong><br><small>${esc(r.issue_type)}</small></td>
                      <td><span class="badge badge-${r.severity.includes('High') || r.severity.includes('Severe') ? 'CRITICAL' : 'HIGH'}">${esc(r.severity)}</span></td>
                      <td>${esc(r.symptoms)}</td>
                      <td>${esc(r.organic_remedy)}</td>
                      <td>${esc(r.chemical_or_ipm_remedy)}</td>
                      <td><small>${esc(r.dataset_source)}</small></td>
                    </tr>
                  `).join('')}
                </tbody>
              </table>
            </div>
          ` : '<p>No active remedies triggered. Select a symptom or pest above to inspect dataset remedies.</p>'}
        </article>

        <article class="card">
          <h3>Suppose If You Are In Other Countries / Regions</h3>
          <p>${esc(carePlan?.other_countries_summary_text || '')}</p>
          ${comparisons.length ? `
            <div class="table-wrap">
              <table>
                <thead><tr><th>Country / Region</th><th>Match</th><th>Temp / Hum</th><th>Moisture / pH</th><th>Irrigation &amp; Freq</th><th>Fertilizer &amp; Pruning</th><th>Notes</th></tr></thead>
                <tbody>
                  ${comparisons.map(c => `
                    <tr class="${c.is_user_country ? 'mine' : ''}">
                      <td><strong>${esc(c.country)}</strong><br><small>${esc(c.region)}</small></td>
                      <td>${c.is_user_country ? '<span class="badge badge-LOW">Your Location</span>' : 'Other Country'}</td>
                      <td>${c.avg_temperature_c ?? '-'}°C / ${c.avg_humidity_pct ?? '-'}%</td>
                      <td>${c.avg_soil_moisture_pct ?? '-'}% / pH ${c.avg_soil_ph ?? '-'}</td>
                      <td>${esc(c.irrigation_method || '-')} ${c.watering_frequency_days ? `(${c.watering_frequency_days}d)` : ''}</td>
                      <td>${esc(c.fertilizer_type || '-')}<br><small>${esc(c.pruning_guidance || '')}</small></td>
                      <td><small>${esc(c.notes)}</small></td>
                    </tr>
                  `).join('')}
                </tbody>
              </table>
            </div>
          ` : '<p>No regional comparison rows in Excel DB for this indoor species.</p>'}
        </article>
      </div>
    `,

    maintenance: () => `
      <div class="stack">
        <article class="card">
          <h3>Log Care Activities Today (Updates Excel Tracker)</h3>
          <p>Mark watering, fertilizing, or pruning as completed today to update your due dates and Excel Maintenance History.</p>
          <div class="row" style="margin-top:12px">
            <button type="button" class="primary care-done-btn" data-activity="watering">Mark Watered Today</button>
            <button type="button" class="primary care-done-btn" data-activity="fertilizing">Mark Fertilized Today</button>
            <button type="button" class="secondary care-done-btn" data-activity="pruning">Mark Pruned Today</button>
          </div>
          <div id="care-done-msg" class="note" style="margin-top:12px" hidden></div>
        </article>

        <article class="card">
          <div class="notif-head">
            <h3>Crop-Specific Field Checklist: ${esc(carePlan?.canonical_crop || crop)}</h3>
            <span class="badge badge-INFO">Synced to Excel (Maintenance_History)</span>
          </div>
          <p class="muted" style="margin-top:6px">Auto-generated from matched Excel datasets for ${esc(carePlan?.canonical_crop || crop)} in ${esc(loc?.country || 'your region')}.</p>
          <div class="notif-list">
            ${checklist.length ? checklist.map(item => {
              const matchedLog = todayLogByTask.get(item.task_id) || todayLogByTask.get(item.title);
              return `
                <div class="maint-item">
                  <label class="maint-check">
                    <input type="checkbox" name="maint_task" value="${esc(item.task_id)}" data-title="${esc(item.title)}" data-log-id="${esc(matchedLog?.log_id || '')}" ${matchedLog ? 'checked' : ''}>
                    <div class="maint-body">
                      <div class="notif-head">
                        <strong>${esc(item.title)}</strong>
                        <span>
                          <span class="badge badge-${esc(item.priority)}">${esc(item.priority)}</span>
                          <span class="badge badge-INFO">${esc(item.category)}</span>
                        </span>
                      </div>
                      <div>${esc(item.details)}</div>
                      <small class="muted">Frequency: ${esc(item.frequency)} | Source: ${esc(item.dataset_source)}</small>
                    </div>
                  </label>
                </div>
              `;
            }).join('') : tasks.map((t, i) => check(t, 'task', i, farm.tasks?.includes(String(i)))).join('')}
          </div>
          <form id="custom-maint-form" style="margin-top:16px">
            <div class="cards">
              ${field('Custom Maintenance Task / Observation', 'task_title', 'required maxlength="200" placeholder="e.g. Applied neem oil spray / checked drip line"')}
              ${field('Notes (optional)', 'notes', 'maxlength="300" placeholder="Dosage, weather, or field observations"')}
            </div>
            <div class="row">
              <button class="secondary">Save Note to Excel History</button>
            </div>
          </form>
        </article>

        <article class="card">
          <h3>Excel Maintenance History (Maintenance_History Sheet)</h3>
          ${maintenanceLogs.length ? `
            <div class="table-wrap">
              <table>
                <thead><tr><th>Date</th><th>Type</th><th>Task / Activity</th><th>Notes</th><th>Action</th></tr></thead>
                <tbody>
                  ${maintenanceLogs.map(lg => `
                    <tr>
                      <td>${esc(lg.completed_date)}</td>
                      <td><span class="badge badge-LOW">${esc(lg.activity_type)}</span></td>
                      <td>${esc(lg.task_title)}</td>
                      <td>${esc(lg.notes || '-')}</td>
                      <td><button type="button" class="secondary maint-del-btn" data-log-id="${esc(lg.log_id)}" style="padding:5px 10px;min-height:auto;font-size:13px">Undo</button></td>
                    </tr>
                  `).join('')}
                </tbody>
              </table>
            </div>
          ` : '<p class="muted" style="margin-top:8px">No maintenance activities logged yet for this crop. Check off a task above or click Mark Watered Today.</p>'}
        </article>
      </div>
    `,

    reminders: () => `
      <div class="stack">
        <article class="card">
          <h3>Timely Notifications (Watering, Fertilizing, Pruning &amp; Other Care)</h3>
          ${exportBar}
          ${notifs.length ? renderNotifCards(notifs) : '<p>No notifications generated yet.</p>'}
        </article>

        <article class="card">
          <h3>30-Day Care Schedule Calendar</h3>
          ${calendar.length ? `
            <div class="table-wrap">
              <table>
                <thead><tr><th>Date</th><th>Category</th><th>Priority</th><th>Task</th><th>Action</th></tr></thead>
                <tbody>
                  ${calendar.slice(0, 30).map(ev => `
                    <tr>
                      <td>${esc(ev.date)}</td>
                      <td>${esc(ev.category)}</td>
                      <td><span class="badge badge-${esc(ev.priority)}">${esc(ev.priority)}</span></td>
                      <td>${esc(ev.task)}</td>
                      <td>${esc(ev.action)}</td>
                    </tr>
                  `).join('')}
                </tbody>
              </table>
            </div>
          ` : '<p>No scheduled events.</p>'}
        </article>
      </div>
    `
  };

  screen.innerHTML = `
    <div class="dash">
      <h1 class="title" tabindex="-1">${esc(pages[route])}</h1>
      <nav class="dashnav" aria-label="Crop information sections">
        ${Object.entries(pages).map(([k, v]) => `<a href="#${esc(k)}" ${k === route ? 'aria-current="page"' : ''}>${esc(v)}</a>`).join('')}
      </nav>
      ${content[route]()}
      <p id="save-status" role="status">${storageOK ? '' : 'Browser storage is unavailable.'}</p>
    </div>
  `;

  if ($('#dl-excel')) $('#dl-excel').onclick = () => downloadReport('excel').catch(err => alert(err.message));
  if ($('#dl-pdf')) $('#dl-pdf').onclick = () => downloadReport('pdf').catch(err => alert(err.message));

  if ($('#remedy-form')) {
    $('#remedy-form').onsubmit = async e => {
      e.preventDefault();
      const fd = new FormData(e.target);
      farm.observed_health_notes = fd.get('observed_health_notes') === 'None' ? null : fd.get('observed_health_notes');
      farm.observed_pest = fd.get('observed_pest') === 'None' ? null : fd.get('observed_pest');
      farm.crop_disease_status = fd.get('crop_disease_status') === 'None' ? null : fd.get('crop_disease_status');
      farm.current_soil_moisture_pct = fd.get('soil_moisture') ? Number(fd.get('soil_moisture')) : null;
      persistFarm();
      await refreshCarePlan({
        observed_health_notes: farm.observed_health_notes,
        observed_pest: farm.observed_pest,
        crop_disease_status: farm.crop_disease_status,
        current_soil_moisture_pct: farm.current_soil_moisture_pct
      });
      dashboard('care');
    };
  }

  screen.querySelectorAll('.care-done-btn').forEach(btn => {
    btn.onclick = async () => {
      const act = btn.dataset.activity;
      const todayStr = todayISO();
      const fieldMap = { watering: 'last_watered_date', fertilizing: 'last_fertilized_date', pruning: 'last_pruned_date' };
      farm[fieldMap[act]] = todayStr;
      persistFarm();
      if (farm.subscription_id) {
        try {
          await api(`/api/reminders/subscriptions/${farm.subscription_id}/complete`, {
            method: 'POST',
            body: JSON.stringify({ activity: act, completed_date: todayStr })
          });
        } catch {}
      } else {
        try {
          await api('/api/maintenance/logs', {
            method: 'POST',
            body: JSON.stringify({
              user_id: auth?.user?.user_id || 'default_user',
              plant_or_crop: crop,
              location: farm.location || '',
              activity_type: act,
              task_id: `activity-${act}`,
              task_title: `Marked ${act} completed`,
              completed_date: todayStr,
              notes: 'Logged from Maintenance tracker'
            })
          });
        } catch {}
      }
      await refreshCarePlan();
      await dashboard('maintenance');
      const m = $('#care-done-msg');
      if (m) {
        m.hidden = false;
        m.className = 'success-box';
        m.textContent = `Logged ${act} on ${todayStr} to Excel Maintenance History. Next reminder due date updated!`;
      }
    };
  });

  if ($('#custom-maint-form')) {
    $('#custom-maint-form').onsubmit = async e => {
      e.preventDefault();
      const fd = new FormData(e.target);
      const title = (fd.get('task_title') || '').toString().trim();
      const notes = (fd.get('notes') || '').toString().trim();
      if (!title) return;
      await api('/api/maintenance/logs', {
        method: 'POST',
        body: JSON.stringify({
          user_id: auth?.user?.user_id || 'default_user',
          subscription_id: farm.subscription_id || null,
          plant_or_crop: crop,
          location: farm.location || '',
          activity_type: 'checklist',
          task_title: title,
          completed_date: todayISO(),
          notes: notes || null
        })
      });
      await dashboard('maintenance');
      $('#save-status').textContent = 'Custom maintenance log saved to Excel.';
    };
  }

  screen.querySelectorAll('.maint-del-btn').forEach(btn => {
    btn.onclick = async () => {
      const logId = btn.dataset.logId;
      if (!logId) return;
      await api(`/api/maintenance/logs/${encodeURIComponent(logId)}`, { method: 'DELETE' });
      await dashboard('maintenance');
      $('#save-status').textContent = 'Removed entry from Excel Maintenance History.';
    };
  });

  screen.onchange = async e => {
    if (e.target.name === 'maint_task') {
      const cb = e.target;
      cb.disabled = true;
      try {
        if (cb.checked) {
          await api('/api/maintenance/logs', {
            method: 'POST',
            body: JSON.stringify({
              user_id: auth?.user?.user_id || 'default_user',
              subscription_id: farm.subscription_id || null,
              plant_or_crop: crop,
              location: farm.location || '',
              activity_type: 'checklist',
              task_id: cb.value,
              task_title: cb.dataset.title || cb.value,
              completed_date: todayISO(),
              notes: 'Completed via Crop-Specific Field Checklist'
            })
          });
          await dashboard('maintenance');
          $('#save-status').textContent = 'Checklist item synced to Excel Maintenance_History.';
        } else if (cb.dataset.logId) {
          await api(`/api/maintenance/logs/${encodeURIComponent(cb.dataset.logId)}`, { method: 'DELETE' });
          await dashboard('maintenance');
          $('#save-status').textContent = 'Checklist item removed from today’s Excel log.';
        }
      } catch (err) {
        cb.disabled = false;
        $('#save-status').textContent = err.message;
      }
      return;
    }
    if (e.target.name === 'task') {
      farm.tasks = [...screen.querySelectorAll('[name=task]:checked')].map(x => x.value);
      persistFarm();
      $('#save-status').textContent = 'Checklist updated.';
    }
  };

  if ($('#question')) {
    $('#question').onsubmit = e => {
      e.preventDefault();
      farm.question = e.target.elements.question.value.trim();
      persistFarm();
      e.target.querySelector('output').textContent = 'Saved on this device.';
    };
  }
}

async function render() {
  const mySeq = ++renderSeq;
  let route = location.hash.slice(1) || '';
  if (!route) {
    if (location.pathname.startsWith('/register')) route = 'register';
    else if (location.pathname.startsWith('/login')) route = 'login';
    else route = 'home';
  }
  const signedIn = isSignedIn();
  if (route === 'guidance') route = (signedIn && farm) ? 'crop' : 'home';
  if (!['home', 'about', 'start', 'edit', 'account', 'login', 'register', 'forgot', ...Object.keys(pages)].includes(route)) route = 'home';
  if (clerkInstance?.user && clerkPendingLocation && !['home', 'about'].includes(route)) route = 'login';
  if (!signedIn && (route in pages || ['account', 'edit', 'start'].includes(route))) {
    if (!(route === 'account' && clerkInstance?.user)) {
      route = 'login';
      history.replaceState(null, '', '/#login');
    }
  } else if (signedIn && route in pages && !farm) {
    route = 'start';
  }
  if (signedIn && !clerkPendingLocation && ['login', 'register', 'forgot'].includes(route)) {
    route = 'account';
    history.replaceState(null, '', '/#account');
  }
  if (location.pathname !== '/' && !['login', 'register'].includes(route)) {
    history.replaceState(null, '', '/#' + route);
  }

  const landing = route === 'home' || route === 'about';
  $('#landing').hidden = !landing;
  screen.hidden = landing;
  screen.onchange = null;
  updateHeaderState();

  document.querySelectorAll('header nav a').forEach(a =>
    a.hash === '#' + route ? a.setAttribute('aria-current', 'page') : a.removeAttribute('aria-current')
  );

  if (landing) {
    screen.replaceChildren();
    if (route === 'about') requestAnimationFrame(() => $('#about').scrollIntoView());
    else window.scrollTo(0, 0);
  } else {
    panel('Loading...', '<p class="note">Preparing your FarmCare page...</p>');
    try {
      if (route === 'start' || route === 'edit') {
        step = 0;
        if (route === 'edit') draft = { ...farm };
        await wizard();
      } else if (route in pages) {
        await dashboard(route);
      } else {
        await account(route);
      }
      if (mySeq !== renderSeq) return;
      focusTitle();
    } catch (err) {
      if (mySeq !== renderSeq) return;
      panel('Something went wrong', `<div class="error-box">${esc(err?.message || 'Unable to load this view.')}</div><p style="margin-top:14px"><a class="btn primary" href="#home">Back to Home</a></p>`);
    }
  }
  const h1 = screen.querySelector('h1');
  document.title = `${landing ? 'Crop care for every farmer' : (h1 ? h1.textContent : 'Dashboard')} | FarmCare`;
}

document.addEventListener('submit', e => {
  for (const el of e.target.querySelectorAll('input[required]:not([type]),textarea[required]')) {
    if (!el.disabled && !el.value.trim()) {
      e.preventDefault();
      e.stopPropagation();
      el.setCustomValidity('Please enter a value.');
      el.reportValidity();
      el.oninput = () => el.setCustomValidity('');
      break;
    }
  }
}, true);

icons();
window.addEventListener('hashchange', render);
if (
  location.pathname.startsWith('/login') ||
  location.pathname.startsWith('/register') ||
  location.pathname.includes('sso-callback') ||
  (location.hash && !['#home', '#about'].includes(location.hash))
) {
  $('#landing').hidden = true;
  screen.hidden = false;
  panel('Loading FarmCare...', '<p class="note">Connecting your account and loading FarmCare...</p>');
}
initClerk()
  .then(() => syncSessionFromCookie())
  .then(() => restoreUserDashboardState())
  .finally(() => render());
