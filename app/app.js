// QMAT Trips — iPhone / Web PWA sharing the exact QMAT Trips Google Sheets & Drive schema

const APP_VERSION = '1.1.3';
const WEB_CLIENT_ID = '501018021150-m3g9dmh9nr98buj9muq4ao7aru89jto9.apps.googleusercontent.com';
const SCOPES = [
  'https://www.googleapis.com/auth/spreadsheets',
  'https://www.googleapis.com/auth/drive.file',
  'openid',
  'email',
  'profile'
].join(' ');

const STORAGE_KEY = 'qmat_trips_pwa_state_v1';
// ?demo=1 runs the app on built-in sample data with no Google access (used by the portfolio site). See demo.js.
const DEMO = new URLSearchParams(location.search).get('demo') === '1';
const SHEETS_BASE = 'https://sheets.googleapis.com/v4/spreadsheets';
const DRIVE_BASE = 'https://www.googleapis.com/drive/v3/files';

const PRESET_CORE = [
  { personId: 'p_donald', displayName: 'Donald', groupType: 'Core', linkedPartnerOf: '', active: true },
  { personId: 'p_eric', displayName: 'Eric', groupType: 'Core', linkedPartnerOf: '', active: true },
  { personId: 'p_ivan', displayName: 'Ivan', groupType: 'Core', linkedPartnerOf: '', active: true },
  { personId: 'p_andrew', displayName: 'Andrew', groupType: 'Core', linkedPartnerOf: '', active: true },
  { personId: 'p_jeff', displayName: 'Jeff', groupType: 'Core', linkedPartnerOf: '', active: true }
];
const PRESET_PARTNERS = [
  { personId: 'p_lauryn', displayName: 'Lauryn', groupType: 'Partner', linkedPartnerOf: 'p_andrew', active: true },
  { personId: 'p_anna', displayName: 'Anna', groupType: 'Partner', linkedPartnerOf: 'p_donald', active: true },
  { personId: 'p_ana', displayName: 'Ana', groupType: 'Partner', linkedPartnerOf: 'p_eric', active: true },
  { personId: 'p_audra', displayName: 'Audra', groupType: 'Partner', linkedPartnerOf: 'p_ivan', active: true }
];
const ALL_PRESETS = [...PRESET_CORE, ...PRESET_PARTNERS];
// Each partner is always paired with the same friend, whether or not the roster stores the link.
const DEFAULT_PARTNER_LINKS = { p_lauryn: 'p_andrew', p_anna: 'p_donald', p_ana: 'p_eric', p_audra: 'p_ivan' };
function effectiveLink(person) {
  return (person.linkedPartnerOf || '').trim() || DEFAULT_PARTNER_LINKS[person.personId] || '';
}

// Who is paired with whom on a trip (mirrors RosterRules.kt).
// A person has at most one partner; a partner can't have a partner of their own; someone removed from the trip
// (active = false) no longer holds a partner slot, but their past expenses stay on the sheet so balances don't change.
const rosterMatches = (p, ref) => !!ref && (p.personId === ref || p.displayName === ref);
function partnerTarget(person, roster) {
  const link = effectiveLink(person);
  if (!link) return null;
  return roster.find((r) => r.personId !== person.personId && rosterMatches(r, link)) || null;
}
function partnerHolder(target, roster, ignoring) {
  return roster.find((q) => q.active !== false && q.personId !== target.personId && q.personId !== ignoring
    && partnerTarget(q, roster)?.personId === target.personId) || null;
}
function availablePartners(roster, forPersonId) {
  return roster.filter((p) => p.active !== false && p.personId !== forPersonId
    && !partnerTarget(p, roster) && !partnerHolder(p, roster, forPersonId));
}
function joinProblem(person, link, roster) {
  if (!link) return '';
  const target = roster.find((r) => r.personId !== person.personId && rosterMatches(r, link));
  if (!target || target.active === false) return '';
  const holder = partnerHolder(target, roster, person.personId);
  if (holder) return `${target.displayName} is already paired with ${holder.displayName} on this trip. Remove ${holder.displayName} first.`;
  const tt = partnerTarget(target, roster);
  if (tt && tt.personId !== person.personId) return `${target.displayName} is already someone's partner on this trip.`;
  return '';
}
const CATEGORIES = ['Food', 'Flights', 'Lodging', 'Transit', 'Activities', 'Drinks', 'Other'];
const VIDEO_EXTS = new Set(['mp4', 'mov', 'm4v', 'avi', 'mkv', 'webm', '3gp', 'wmv', 'flv', 'mpeg', 'mpg']);
const ALLOWED_MIMES = new Set(['image/jpeg', 'image/jpg', 'image/png', 'image/webp', 'image/heic', 'image/heif']);

const state = {
  session: { email: '', displayName: '', accessToken: '', expiresAt: 0 },
  spreadsheetId: '',
  spreadsheetUrl: '',
  selectedIdentity: 'Donald',
  trips: [],
  workspaces: {},
  activeTripId: null,
  activeTab: 'expenses',
  agendaMode: 'daily',
  selectedAgendaDate: null,
  selectedPersonDraft: null,
  photoDayFilter: 'ALL',
  coupleView: false,
  expView: 'settle',
  syncStatus: 'idle', // idle | syncing | synced | error
  syncError: '',
  dismissedInstallBanner: false,
  pendingOps: [],
  lastSyncedAt: 0
};

let tokenClient = null;
let pendingTokenResolve = null;
let pendingTokenReject = null;

function loadStored() {
  if (DEMO) return;
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) return;
    const saved = JSON.parse(raw);
    if (saved.session) state.session = saved.session;
    if (saved.spreadsheetId) state.spreadsheetId = saved.spreadsheetId;
    if (saved.spreadsheetUrl) state.spreadsheetUrl = saved.spreadsheetUrl;
    if (saved.selectedIdentity) state.selectedIdentity = saved.selectedIdentity;
    if (saved.dismissedInstallBanner) state.dismissedInstallBanner = true;
    if (Array.isArray(saved.trips)) state.trips = saved.trips;
    if (saved.workspaces && typeof saved.workspaces === 'object') state.workspaces = saved.workspaces;
    if (saved.lastSyncedAt) state.lastSyncedAt = saved.lastSyncedAt;
    // Changes waiting to sync only belong to the sheet they were made for.
    if (Array.isArray(saved.pendingOps) && saved.queueSheetId && saved.queueSheetId === saved.spreadsheetId) state.pendingOps = saved.pendingOps;
  } catch (_) {}
}

function saveStored() {
  if (DEMO) return;
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify({
      session: state.session,
      spreadsheetId: state.spreadsheetId,
      spreadsheetUrl: state.spreadsheetUrl,
      selectedIdentity: state.selectedIdentity,
      dismissedInstallBanner: state.dismissedInstallBanner,
      trips: state.trips,
      workspaces: state.workspaces,
      lastSyncedAt: state.lastSyncedAt,
      pendingOps: state.pendingOps,
      queueSheetId: state.spreadsheetId
    }));
  } catch (_) {}
}

function showToast(msg) {
  const el = document.getElementById('toast');
  el.textContent = /failed to fetch|networkerror|load failed|network request failed/i.test(String(msg)) ? "Can't reach Google right now. Check your connection and try again." : msg;
  el.classList.remove('hidden');
  clearTimeout(showToast._t);
  showToast._t = setTimeout(() => el.classList.add('hidden'), 3800);
}

function esc(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function linkifyHtml(text) {
  const safe = esc(text);
  return safe.replace(/(https?:\/\/[^\s<]+)/g, (url) =>
    `<a href="${url}" target="_blank" rel="noopener noreferrer">${url}</a>`
  ).replace(/\n/g, '<br>');
}

function roundCents(n) {
  return Math.round((Number(n) + Number.EPSILON) * 100) / 100;
}

function formatMoney(amount, currency = 'USD') {
  try {
    return new Intl.NumberFormat('en-US', { style: 'currency', currency: currency || 'USD' }).format(amount || 0);
  } catch {
    return `${currency} ${(amount || 0).toFixed(2)}`;
  }
}

function uuid() {
  if (crypto && crypto.randomUUID) return crypto.randomUUID();
  return 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, (c) => {
    const r = (Math.random() * 16) | 0;
    return (c === 'x' ? r : (r & 0x3) | 0x8).toString(16);
  });
}

function isStandaloneIos() {
  return window.navigator.standalone === true || window.matchMedia('(display-mode: standalone)').matches;
}

function isIosSafariBrowser() {
  return /iPhone|iPad|iPod/.test(navigator.userAgent) && !isStandaloneIos();
}

// --- Google OAuth via Google Identity Services ---
function ensureGsiClient() {
  if (tokenClient) return tokenClient;
  if (!window.google?.accounts?.oauth2) {
    throw new Error('Google Sign-In script is still loading. Try again in a moment.');
  }
  tokenClient = window.google.accounts.oauth2.initTokenClient({
    client_id: WEB_CLIENT_ID,
    scope: SCOPES,
    callback: async (resp) => {
      if (resp.error) {
        pendingTokenReject?.(new Error(resp.error_description || resp.error));
        pendingTokenResolve = pendingTokenReject = null;
        return;
      }
      const expiresAt = Date.now() + ((Number(resp.expires_in) || 3500) - 60) * 1000;
      state.session.accessToken = resp.access_token;
      state.session.expiresAt = expiresAt;
      try {
        const uResp = await fetch('https://www.googleapis.com/oauth2/v3/userinfo', {
          headers: { Authorization: `Bearer ${resp.access_token}` }
        });
        if (uResp.ok) {
          const info = await uResp.json();
          state.session.email = info.email || state.session.email || 'signed-in@google';
          state.session.displayName = info.name || info.email?.split('@')[0] || 'QMAT Member';
          const first = state.session.displayName.split(' ')[0].toLowerCase();
          const match = ALL_PRESETS.find((p) => p.displayName.toLowerCase() === first);
          if (match && (!state.selectedIdentity || state.selectedIdentity === 'Donald')) {
            state.selectedIdentity = match.displayName;
          }
        }
      } catch (_) {}
      saveStored();
      pendingTokenResolve?.(resp.access_token);
      pendingTokenResolve = pendingTokenReject = null;
    }
  });
  return tokenClient;
}

function signInWithGoogle(promptType = 'select_account') {
  return new Promise((resolve, reject) => {
    try {
      const client = ensureGsiClient();
      pendingTokenResolve = resolve;
      pendingTokenReject = reject;
      client.requestAccessToken({ prompt: promptType });
    } catch (err) {
      reject(err);
    }
  });
}

async function getValidToken(forceRefresh = false) {
  if (!forceRefresh && state.session.accessToken && Date.now() < state.session.expiresAt) {
    return state.session.accessToken;
  }
  try {
    return await signInWithGoogle('');
  } catch (_) {
    throw new Error('Tap Retry / Re-auth to refresh Google access.');
  }
}

async function apiFetch(url, options = {}) {
  let token = await getValidToken(false);
  let res = await fetch(url, {
    ...options,
    headers: {
      Authorization: `Bearer ${token}`,
      ...(options.headers || {})
    }
  });
  if (res.status === 401) {
    state.session.expiresAt = 0;
    saveStored();
    token = await getValidToken(true);
    res = await fetch(url, {
      ...options,
      headers: {
        Authorization: `Bearer ${token}`,
        ...(options.headers || {})
      }
    });
  }
  if (!res.ok) {
    let msg = `API error (${res.status})`;
    try {
      const errJson = await res.json();
      if (errJson?.error?.message) msg = errJson.error.message;
    } catch (_) {}
    if (res.status === 403) msg = 'No edit permission on this Google Sheet. Ask Donald for Editor access.';
    throw new Error(msg);
  }
  return res.json();
}

// --- Sheets & Drive API Helpers ---
async function createSpreadsheet(title, tabTitles) {
  return apiFetch(SHEETS_BASE, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      properties: { title },
      sheets: tabTitles.map((t) => ({ properties: { title: t } }))
    })
  });
}

async function getSheetMap(spreadsheetId) {
  const data = await apiFetch(`${SHEETS_BASE}/${spreadsheetId}?fields=sheets.properties`);
  const map = {};
  (data.sheets || []).forEach((s) => {
    map[s.properties.title] = s.properties.sheetId;
  });
  return map;
}

async function ensureTabsExist(spreadsheetId, requiredTabs) {
  const current = await getSheetMap(spreadsheetId);
  const missing = requiredTabs.filter((t) => !(t in current));
  if (missing.length === 0) return current;
  await apiFetch(`${SHEETS_BASE}/${spreadsheetId}:batchUpdate`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      requests: missing.map((title) => ({ addSheet: { properties: { title } } }))
    })
  });
  return getSheetMap(spreadsheetId);
}

async function getValues(spreadsheetId, rangeA1, valueRenderOption = 'UNFORMATTED_VALUE') {
  const encoded = encodeURIComponent(rangeA1);
  const data = await apiFetch(`${SHEETS_BASE}/${spreadsheetId}/values/${encoded}?valueRenderOption=${valueRenderOption}`);
  return (data.values || []).map((row) => row.map((c) => (c == null ? '' : String(c))));
}

async function updateValues(spreadsheetId, rangeA1, values) {
  const encoded = encodeURIComponent(rangeA1);
  return apiFetch(`${SHEETS_BASE}/${spreadsheetId}/values/${encoded}?valueInputOption=USER_ENTERED`, {
    method: 'PUT',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ range: rangeA1, majorDimension: 'ROWS', values })
  });
}

async function appendValues(spreadsheetId, rangeA1, values) {
  const encoded = encodeURIComponent(rangeA1);
  return apiFetch(`${SHEETS_BASE}/${spreadsheetId}/values/${encoded}:append?valueInputOption=USER_ENTERED&insertDataOption=INSERT_ROWS`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ majorDimension: 'ROWS', values })
  });
}

async function clearRange(spreadsheetId, rangeA1) {
  const encoded = encodeURIComponent(rangeA1);
  return apiFetch(`${SHEETS_BASE}/${spreadsheetId}/values/${encoded}:clear`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: '{}'
  });
}

async function duplicateSheet(spreadsheetId, sourceSheetId, newTitle) {
  return apiFetch(`${SHEETS_BASE}/${spreadsheetId}:batchUpdate`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ requests: [{ duplicateSheet: { sourceSheetId, newSheetName: newTitle } }] })
  });
}

// --- Cosmetic sheet formatting: never let a formatting failure stop a trip from loading. ---
const rgb = (hex) => ({ red: ((hex >> 16) & 255) / 255, green: ((hex >> 8) & 255) / 255, blue: (hex & 255) / 255 });
const textFmt = (o = {}) => {
  const t = {};
  if (o.bold != null) t.bold = o.bold;
  if (o.italic != null) t.italic = o.italic;
  if (o.size != null) t.fontSize = o.size;
  if (o.color != null) t.foregroundColor = rgb(o.color);
  if (o.font != null) t.fontFamily = o.font;
  return t;
};
const fmtReq = (sheetId, r0, r1, c0, c1, format, fields) => ({
  repeatCell: {
    range: { sheetId, startRowIndex: r0, endRowIndex: r1, startColumnIndex: c0, endColumnIndex: c1 },
    cell: { userEnteredFormat: format }, fields
  }
});
const colWidthReq = (sheetId, c0, c1, px) => ({
  updateDimensionProperties: { range: { sheetId, dimension: 'COLUMNS', startIndex: c0, endIndex: c1 }, properties: { pixelSize: px }, fields: 'pixelSize' }
});
const rowHeightReq = (sheetId, r0, r1, px) => ({
  updateDimensionProperties: { range: { sheetId, dimension: 'ROWS', startIndex: r0, endIndex: r1 }, properties: { pixelSize: px }, fields: 'pixelSize' }
});
const sheetPropsReq = (sheetId, frozenRows, tabColor) => {
  const properties = { sheetId };
  const fields = [];
  if (frozenRows != null) { properties.gridProperties = { frozenRowCount: frozenRows }; fields.push('gridProperties.frozenRowCount'); }
  if (tabColor != null) { properties.tabColor = rgb(tabColor); fields.push('tabColor'); }
  return { updateSheetProperties: { properties, fields: fields.join(',') } };
};
async function sheetsBatch(spreadsheetId, requests) {
  return apiFetch(`${SHEETS_BASE}/${spreadsheetId}:batchUpdate`, {
    method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ requests })
  });
}

async function formatExpensesTab(spreadsheetId, sheetId, personCount) {
  const font = 'Montserrat';
  const ink = 0x0F2A44, blue = 0x1F5FD6, grey = 0x8A9AA8, white = 0xFFFFFF, canvas = 0xF6F8FB;
  const firstPerson = 12;
  const lastPerson = firstPerson + Math.max(personCount, 1);
  const headerIdx = EXP_HEADER_ROW - 1;
  const money = '#,##0.00';
  const signed = '[Color10]#,##0.00;[Red]-#,##0.00;#,##0.00';
  const num = (pattern) => ({ numberFormat: { type: 'NUMBER', pattern } });
  const right = { horizontalAlignment: 'RIGHT' };
  const requests = [
    fmtReq(sheetId, 0, 1000, 0, 52, { textFormat: textFmt({ font, size: 10, color: ink }), verticalAlignment: 'MIDDLE' }, 'userEnteredFormat(textFormat,verticalAlignment)'),
    fmtReq(sheetId, 0, 1, 0, 12, { textFormat: textFmt({ bold: true, size: 16, color: blue, font }) }, 'userEnteredFormat.textFormat'),
    fmtReq(sheetId, 0, 1, 10, 12, { textFormat: textFmt({ bold: true, size: 10, color: ink, font }), ...right }, 'userEnteredFormat(textFormat,horizontalAlignment)'),
    fmtReq(sheetId, 0, 1, 11, 12, num(money), 'userEnteredFormat.numberFormat'),
    rowHeightReq(sheetId, 0, 1, 40),
    fmtReq(sheetId, 1, 2, 0, lastPerson, { backgroundColor: rgb(blue), textFormat: textFmt({ bold: true, size: 10, color: white, font }) }, 'userEnteredFormat(backgroundColor,textFormat)'),
    fmtReq(sheetId, 1, 2, firstPerson, lastPerson, right, 'userEnteredFormat.horizontalAlignment'),
    fmtReq(sheetId, 1, 2, 7, 9, right, 'userEnteredFormat.horizontalAlignment'),
    fmtReq(sheetId, 2, 8, 0, lastPerson, { backgroundColor: rgb(canvas) }, 'userEnteredFormat.backgroundColor'),
    fmtReq(sheetId, 2, 7, firstPerson, lastPerson, num(money), 'userEnteredFormat.numberFormat'),
    fmtReq(sheetId, 2, 8, firstPerson, lastPerson, right, 'userEnteredFormat.horizontalAlignment'),
    fmtReq(sheetId, 6, 7, 0, lastPerson, { textFormat: textFmt({ bold: true, font }) }, 'userEnteredFormat.textFormat'),
    fmtReq(sheetId, 6, 7, firstPerson, lastPerson, num(signed), 'userEnteredFormat.numberFormat'),
    fmtReq(sheetId, 2, 12, 5, 7, { textFormat: textFmt({ bold: true, font }) }, 'userEnteredFormat.textFormat'),
    fmtReq(sheetId, 2, 12, 7, 8, { ...num(money), textFormat: textFmt({ bold: true, font }) }, 'userEnteredFormat(numberFormat,textFormat)'),
    fmtReq(sheetId, 1, 12, 8, 9, { textFormat: textFmt({ size: 8, color: grey, font }), ...num(money) }, 'userEnteredFormat(textFormat,numberFormat)'),
    fmtReq(sheetId, 8, 12, 0, 5, { textFormat: textFmt({ italic: true, size: 8, color: grey, font }) }, 'userEnteredFormat.textFormat'),
    fmtReq(sheetId, 8, 12, firstPerson, lastPerson, { textFormat: textFmt({ size: 8, color: grey, font }), ...num(money), ...right }, 'userEnteredFormat(textFormat,numberFormat,horizontalAlignment)'),
    fmtReq(sheetId, 12, 13, 0, lastPerson, { textFormat: textFmt({ italic: true, size: 8, color: grey, font }) }, 'userEnteredFormat.textFormat'),
    fmtReq(sheetId, 12, 13, firstPerson, lastPerson, right, 'userEnteredFormat.horizontalAlignment'),
    fmtReq(sheetId, headerIdx, headerIdx + 1, 0, lastPerson, { backgroundColor: rgb(ink), textFormat: textFmt({ bold: true, size: 10, color: white, font }) }, 'userEnteredFormat(backgroundColor,textFormat)'),
    fmtReq(sheetId, headerIdx, headerIdx + 1, 6, 10, right, 'userEnteredFormat.horizontalAlignment'),
    fmtReq(sheetId, headerIdx, headerIdx + 1, firstPerson, lastPerson, right, 'userEnteredFormat.horizontalAlignment'),
    rowHeightReq(sheetId, headerIdx, headerIdx + 1, 30),
    fmtReq(sheetId, headerIdx + 1, 1000, 1, 2, { numberFormat: { type: 'DATE', pattern: 'yyyy-mm-dd' } }, 'userEnteredFormat.numberFormat'),
    fmtReq(sheetId, headerIdx + 1, 1000, 6, 7, num(money), 'userEnteredFormat.numberFormat'),
    fmtReq(sheetId, headerIdx + 1, 1000, 8, 9, num('0.0000##'), 'userEnteredFormat.numberFormat'),
    fmtReq(sheetId, headerIdx + 1, 1000, 9, 10, num(money), 'userEnteredFormat.numberFormat'),
    fmtReq(sheetId, headerIdx + 1, 1000, firstPerson, 52, num(money), 'userEnteredFormat.numberFormat'),
    colWidthReq(sheetId, 0, 1, 230), colWidthReq(sheetId, 1, 2, 95), colWidthReq(sheetId, 2, 3, 85),
    colWidthReq(sheetId, 3, 4, 190), colWidthReq(sheetId, 4, 5, 110), colWidthReq(sheetId, 5, 8, 105),
    colWidthReq(sheetId, 8, 9, 90), colWidthReq(sheetId, 9, 11, 105), colWidthReq(sheetId, 11, 12, 160),
    colWidthReq(sheetId, firstPerson, 52, 95),
    sheetPropsReq(sheetId, null, blue)
  ];
  await sheetsBatch(spreadsheetId, requests);
}

async function formatTableTab(spreadsheetId, sheetId, columnCount, widths) {
  const font = 'Montserrat';
  const n = Math.max(columnCount, 1);
  const requests = [
    fmtReq(sheetId, 0, 1000, 0, n, { textFormat: textFmt({ font, size: 10, color: 0x0F2A44 }), verticalAlignment: 'MIDDLE' }, 'userEnteredFormat(textFormat,verticalAlignment)'),
    fmtReq(sheetId, 0, 1, 0, n, { backgroundColor: rgb(0x0F2A44), textFormat: textFmt({ bold: true, size: 10, color: 0xFFFFFF, font }) }, 'userEnteredFormat(backgroundColor,textFormat)'),
    rowHeightReq(sheetId, 0, 1, 30),
    ...widths.map((px, i) => colWidthReq(sheetId, i, i + 1, px)),
    sheetPropsReq(sheetId, 1, null)
  ];
  await sheetsBatch(spreadsheetId, requests);
}

async function formatSettingsTab(spreadsheetId, sheetId, sectionRows) {
  const font = 'Montserrat';
  const requests = [
    fmtReq(sheetId, 0, 300, 0, 6, { textFormat: textFmt({ font, size: 10, color: 0x0F2A44 }), verticalAlignment: 'MIDDLE' }, 'userEnteredFormat(textFormat,verticalAlignment)'),
    fmtReq(sheetId, 0, 300, 0, 1, { textFormat: textFmt({ bold: true, font }) }, 'userEnteredFormat.textFormat'),
    ...sectionRows.map((r) => fmtReq(sheetId, r, r + 1, 0, 6, { backgroundColor: rgb(0x1F5FD6), textFormat: textFmt({ bold: true, color: 0xFFFFFF, font }) }, 'userEnteredFormat(backgroundColor,textFormat)')),
    colWidthReq(sheetId, 0, 1, 200), colWidthReq(sheetId, 1, 2, 260), colWidthReq(sheetId, 2, 6, 140),
    sheetPropsReq(sheetId, null, 0x8A9AA8)
  ];
  await sheetsBatch(spreadsheetId, requests);
}

async function deleteSheetTab(spreadsheetId, sheetId) {
  return sheetsBatch(spreadsheetId, [{ deleteSheet: { sheetId } }]);
}

// Tidies every tab of a trip. Cosmetic only, so each step is allowed to fail quietly.
async function formatTripTabsQuietly(summary, roster, settingsRows) {
  let ids = {};
  try { ids = await getSheetMap(state.spreadsheetId); } catch (_) { return; }
  const quiet = async (fn) => { try { await fn(); } catch (_) {} };
  if (ids[summary.expensesTabName] != null) await quiet(() => formatExpensesTab(state.spreadsheetId, ids[summary.expensesTabName], roster.length));
  if (ids[summary.agendaTabName] != null) await quiet(() => formatTableTab(state.spreadsheetId, ids[summary.agendaTabName], AGENDA_HEADERS.length, [95, 50, 170, 320, 220, 280, 220]));
  if (ids[summary.photosTabName] != null) await quiet(() => formatTableTab(state.spreadsheetId, ids[summary.photosTabName], 8, [200, 170, 120, 95, 200, 230, 260, 110]));
  if (ids['Trips_Index'] != null) await quiet(() => formatTableTab(state.spreadsheetId, ids['Trips_Index'], 12, [90, 200, 160, 95, 95, 100, 200, 200, 230, 230, 230, 90]));
  if (ids[summary.settingsTabName] != null) {
    const sections = [];
    (settingsRows || []).forEach((row, i) => { if (['Key', 'FX_RATES', 'ROSTER'].includes(((row || [])[0] || '').trim())) sections.push(i); });
    await quiet(() => formatSettingsTab(state.spreadsheetId, ids[summary.settingsTabName], sections));
  }
}

async function deleteRow(spreadsheetId, sheetId, oneBasedRow) {
  return apiFetch(`${SHEETS_BASE}/${spreadsheetId}:batchUpdate`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      requests: [{
        deleteDimension: {
          range: { sheetId, dimension: 'ROWS', startIndex: oneBasedRow - 1, endIndex: oneBasedRow }
        }
      }]
    })
  });
}

async function ensureDriveFolder(name, parentId = null) {
  const q = `mimeType='application/vnd.google-apps.folder' and trashed=false and name='${name.replace(/'/g, "\\'")}'${parentId ? ` and '${parentId}' in parents` : ''}`;
  const res = await apiFetch(`${DRIVE_BASE}?q=${encodeURIComponent(q)}&fields=files(id,name)&pageSize=5`);
  if (res.files?.length) return res.files[0].id;
  const created = await apiFetch(`${DRIVE_BASE}?fields=id`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      name,
      mimeType: 'application/vnd.google-apps.folder',
      ...(parentId ? { parents: [parentId] } : {})
    })
  });
  return created.id;
}

async function uploadImageToDrive(folderId, fileName, mimeType, fileOrBlob) {
  if (DEMO) { // keep the picture in this browser tab only
    const fileId = uuid();
    return { fileId, imageUrl: URL.createObjectURL(fileOrBlob) };
  }
  const token = await getValidToken();
  const metadata = new Blob([JSON.stringify({ name: fileName, parents: [folderId] })], { type: 'application/json' });
  const form = new FormData();
  form.append('metadata', metadata);
  form.append('file', fileOrBlob, fileName);

  const res = await fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&fields=id', {
    method: 'POST',
    headers: { Authorization: `Bearer ${token}` },
    body: form
  });
  if (!res.ok) throw new Error(`Drive upload failed (${res.status})`);
  const { id } = await res.json();

  await fetch(`${DRIVE_BASE}/${id}/permissions`, {
    method: 'POST',
    headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' },
    body: JSON.stringify({ role: 'reader', type: 'anyone' })
  }).catch(() => {});

  return { fileId: id, imageUrl: `https://drive.google.com/uc?export=view&id=${id}` };
}

async function uploadToTripOrPersonalFolder(preferredFolderId, tripName, fileName, mimeType, fileBlob) {
  if (preferredFolderId) {
    try {
      return await uploadImageToDrive(preferredFolderId, fileName, mimeType, fileBlob);
    } catch (_) {}
  }
  const root = await ensureDriveFolder('QMAT Trips Photos');
  const tripFolder = await ensureDriveFolder(tripName, root);
  return uploadImageToDrive(tripFolder, fileName, mimeType, fileBlob);
}

// --- Schema & Ledger Engine (matches Android SheetSchemaBuilder + LedgerEngine) ---
function columnLetter(zeroIdx) {
  let idx = zeroIdx;
  let s = '';
  while (idx >= 0) {
    s = String.fromCharCode(65 + (idx % 26)) + s;
    idx = Math.floor(idx / 26) - 1;
  }
  return s;
}

// --- Dates: Google Sheets turns "2026-12-12" into a serial number (46368) ---
const SHEETS_EPOCH_MS = Date.UTC(1899, 11, 30);
function normalizeDate(raw) {
  const text = String(raw == null ? '' : raw).trim().replace(/^'/, '').trim();
  if (!text) return '';
  if (/^-?\d+(\.\d+)?$/.test(text)) {
    const n = Number(text);
    if (n < 20000 || n > 80000) return text;
    return new Date(SHEETS_EPOCH_MS + Math.floor(n) * 86400000).toISOString().slice(0, 10);
  }
  if (/^\d{4}-\d{2}-\d{2}/.test(text)) return text.slice(0, 10);
  const us = text.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (us) return `${us[3]}-${us[1].padStart(2, '0')}-${us[2].padStart(2, '0')}`;
  return text;
}
// Written with a leading apostrophe so Sheets keeps it as plain text.
function textCell(v) { return v ? `'${v}` : ''; }
function dateCell(v) { return textCell(normalizeDate(v)); }
function formatLongDate(iso) {
  const d = new Date(`${normalizeDate(iso)}T00:00:00Z`);
  if (isNaN(d)) return iso;
  return d.toLocaleDateString('en-US', { weekday: 'short', month: 'short', day: 'numeric', timeZone: 'UTC' });
}
function formatLongDateFull(iso) {
  const d = new Date(`${normalizeDate(iso)}T00:00:00Z`);
  if (isNaN(d)) return iso;
  return d.toLocaleDateString('en-US', { month: 'short', day: 'numeric', year: 'numeric', timeZone: 'UTC' });
}
function formatFullDate(iso) {
  const d = new Date(`${normalizeDate(iso)}T00:00:00Z`);
  if (isNaN(d)) return iso;
  return d.toLocaleDateString('en-US', { weekday: 'long', month: 'long', day: 'numeric', timeZone: 'UTC' });
}

// --- Tab names: "<Trip name> Expenses" (no IDs, no underscores) ---
function cleanTabBase(tripName) {
  const cleaned = (tripName || '').replace(/['\u2019]/g, '').replace(/[\[\]*?:/\\]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 60).trim();
  return cleaned || 'Trip';
}
function buildTabNames(tripName, existingTitles) {
  const taken = new Set(Object.keys(existingTitles || {}).map((t) => t.toLowerCase()));
  const base = cleanTabBase(tripName);
  for (let counter = 1; ; counter++) {
    const prefix = counter === 1 ? base : `${base} ${counter}`;
    const names = {
      settings: `${prefix} Settings`, expenses: `${prefix} Expenses`, agenda: `${prefix} Agenda`,
      photos: `${prefix} Photos`
    };
    if (!Object.values(names).some((n) => taken.has(n.toLowerCase()))) return names;
  }
}
function defaultTabName(tripName, suffix) { return `${cleanTabBase(tripName)} ${suffix}`; }
function siblingTabName(expensesTabName, suffix) {
  if (expensesTabName.endsWith(' Expenses') || expensesTabName.endsWith('_Expenses')) {
    return expensesTabName.slice(0, -'Expenses'.length) + suffix;
  }
  return `${expensesTabName} ${suffix}`;
}
function quoteTab(tab) { return `'${tab.replace(/'/g, "''")}'`; }

function extractSpreadsheetId(input) {
  const t = (input || '').trim();
  const m = t.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
  if (m) return m[1];
  return /^[a-zA-Z0-9-_]{20,}$/.test(t) ? t : null;
}

function enumerateDays(startDate, endDate) {
  if (!startDate) return [];
  const start = new Date(`${startDate}T00:00:00`);
  const end = new Date(`${endDate || startDate}T00:00:00`);
  if (isNaN(start.getTime())) return [startDate];
  const out = [];
  const cur = new Date(start);
  let guard = 0;
  while (cur <= end && guard < 180) {
    out.push(cur.toISOString().slice(0, 10));
    cur.setDate(cur.getDate() + 1);
    guard++;
  }
  return out.length ? out : [startDate];
}

function selectAutoDate(startDate, endDate) {
  const days = enumerateDays(startDate, endDate);
  if (!days.length) return { date: startDate, phase: 'UPCOMING' };
  const todayStr = new Date().toLocaleDateString('en-CA', { timeZone: 'America/Chicago' });
  if (todayStr < days[0]) return { date: days[0], phase: 'UPCOMING' };
  if (todayStr > days[days.length - 1]) return { date: days[0], phase: 'COMPLETED' };
  const idx = days.indexOf(todayStr);
  return { date: idx >= 0 ? days[idx] : days[0], phase: 'ACTIVE' };
}

function formatShortDate(iso) {
  const parts = (iso || '').split('-');
  if (parts.length !== 3) return iso;
  return `${Number(parts[1])}/${Number(parts[2])}`;
}

function latestFxRate(history, code, baseCurrency) {
  if ((code || '').toUpperCase() === (baseCurrency || 'USD').toUpperCase()) return 1.0;
  const matches = history.filter((r) => r.currencyCode.toUpperCase() === code.toUpperCase());
  if (!matches.length) return 1.0;
  matches.sort((a, b) => a.effectiveTimestamp.localeCompare(b.effectiveTimestamp));
  return matches[matches.length - 1].rateToBase;
}

function computeSplitAllocations(baseAmount, splitMode, beneficiaryIds, customValues = {}) {
  if (!beneficiaryIds.length) throw new Error('Select at least one person.');
  const totalCents = Math.round(baseAmount * 100);
  const alloc = {};

  if (splitMode === 'EQUAL') {
    const k = beneficiaryIds.length;
    const each = Math.floor(totalCents / k);
    const rem = totalCents - each * k;
    beneficiaryIds.forEach((pid, i) => {
      alloc[pid] = (i === 0 ? each + rem : each) / 100;
    });
    return alloc;
  }

  if (splitMode === 'DIRECT_PAYMENT') {
    if (beneficiaryIds.length !== 1) throw new Error('Payment must have one recipient.');
    alloc[beneficiaryIds[0]] = totalCents / 100;
    return alloc;
  }

  if (splitMode === 'EXACT_AMOUNTS') {
    let sumCents = 0;
    beneficiaryIds.forEach((pid) => {
      const c = Math.round((Number(customValues[pid]) || 0) * 100);
      alloc[pid] = c / 100;
      sumCents += c;
    });
    const diff = totalCents - sumCents;
    if (Math.abs(diff) > 2) {
      throw new Error(`Exact splits sum to ${(sumCents / 100).toFixed(2)}, expected ${(totalCents / 100).toFixed(2)}.`);
    }
    alloc[beneficiaryIds[0]] = roundCents(alloc[beneficiaryIds[0]] + diff / 100);
    return alloc;
  }

  if (splitMode === 'SHARES') {
    const totalW = beneficiaryIds.reduce((s, pid) => s + Math.max(0, Number(customValues[pid]) || 0), 0);
    if (totalW <= 0) throw new Error('Total shares must be > 0.');
    let sumCents = 0;
    let firstPos = beneficiaryIds[0];
    beneficiaryIds.forEach((pid) => {
      const w = Math.max(0, Number(customValues[pid]) || 0);
      if (w > 0 && (Number(customValues[firstPos]) || 0) <= 0) firstPos = pid;
      const c = Math.floor((totalCents * w) / totalW);
      alloc[pid] = c / 100;
      sumCents += c;
    });
    alloc[firstPos] = roundCents(alloc[firstPos] + (totalCents - sumCents) / 100);
    return alloc;
  }

  if (splitMode === 'PERCENTAGES') {
    const totalPct = beneficiaryIds.reduce((s, pid) => s + (Number(customValues[pid]) || 0), 0);
    if (Math.abs(totalPct - 100) > 0.05) {
      throw new Error(`Percentages sum to ${totalPct.toFixed(1)}%, must equal 100%.`);
    }
    let sumCents = 0;
    let firstPos = beneficiaryIds[0];
    beneficiaryIds.forEach((pid) => {
      const p = Number(customValues[pid]) || 0;
      if (p > 0 && (Number(customValues[firstPos]) || 0) <= 0) firstPos = pid;
      const c = Math.floor((totalCents * p) / 100);
      alloc[pid] = c / 100;
      sumCents += c;
    });
    alloc[firstPos] = roundCents(alloc[firstPos] + (totalCents - sumCents) / 100);
    return alloc;
  }

  return alloc;
}

function resolvePersonId(roster, personId, exactName) {
  if (personId) {
    const m = roster.find((p) => p.personId === personId);
    if (m) return m.personId;
  }
  if (exactName) {
    const exact = roster.find((p) => p.displayName === exactName);
    if (exact) return exact.personId;
    const ci = roster.find((p) => p.displayName.toLowerCase() === exactName.toLowerCase());
    if (ci) return ci.personId;
  }
  return null;
}

function computeBalances(roster, entries) {
  const map = {};
  roster.forEach((p) => {
    map[p.personId] = { person: p, expensePaid: 0, expenseShare: 0, paymentsSent: 0, paymentsReceived: 0, netBalance: 0 };
  });
  entries.forEach((e) => {
    const payerId = resolvePersonId(roster, e.paidByPersonId, e.paidByName);
    if (e.type === 'EXPENSE') {
      if (payerId && map[payerId]) map[payerId].expensePaid += e.baseAmount;
      Object.entries(e.allocationsByPersonId || {}).forEach(([pid, amt]) => {
        if (map[pid]) map[pid].expenseShare += amt;
      });
    } else {
      if (payerId && map[payerId]) map[payerId].paymentsSent += e.baseAmount;
      Object.entries(e.allocationsByPersonId || {}).forEach(([pid, amt]) => {
        if (map[pid]) map[pid].paymentsReceived += amt;
      });
    }
  });
  return roster.map((p) => {
    const b = map[p.personId];
    b.expensePaid = roundCents(b.expensePaid);
    b.expenseShare = roundCents(b.expenseShare);
    b.paymentsSent = roundCents(b.paymentsSent);
    b.paymentsReceived = roundCents(b.paymentsReceived);
    b.netBalance = roundCents(b.expensePaid - b.expenseShare + b.paymentsSent - b.paymentsReceived);
    return b;
  });
}

function computeCoupleBalances(roster, personBalances) {
  const groups = {};
  personBalances.forEach((pb) => {
    const link = effectiveLink(pb.person);
    const target = link ? roster.find((r) => r.personId === link || r.displayName === link) : null;
    const key = target && target.personId !== pb.person.personId ? target.personId : pb.person.personId;
    if (!groups[key]) groups[key] = [];
    groups[key].push(pb);
  });
  return Object.entries(groups).map(([key, members]) => {
    const sorted = [...members].sort((a, b) => (a.person.groupType === 'Core' ? 0 : 1) - (b.person.groupType === 'Core' ? 0 : 1));
    return {
      coupleKey: key,
      // Someone removed from the trip keeps their money in the couple but is left out of the name.
      displayLabel: (sorted.filter((m) => m.person.active !== false).length ? sorted.filter((m) => m.person.active !== false) : sorted).map((m) => m.person.displayName).join(' + '),
      primaryPersonId: sorted[0].person.personId,
      expensePaid: roundCents(members.reduce((s, m) => s + m.expensePaid, 0)),
      expenseShare: roundCents(members.reduce((s, m) => s + m.expenseShare, 0)),
      netBalance: roundCents(members.reduce((s, m) => s + m.netBalance, 0))
    };
  });
}

function simplifyTransfers(nodes) {
  const debtors = nodes.filter((n) => n.net < -0.01).map((n) => ({ ...n, amt: Math.abs(n.net) })).sort((a, b) => b.amt - a.amt);
  const creditors = nodes.filter((n) => n.net > 0.01).map((n) => ({ ...n, amt: n.net })).sort((a, b) => b.amt - a.amt);
  const res = [];
  let i = 0, j = 0;
  while (i < debtors.length && j < creditors.length) {
    const d = debtors[i], c = creditors[j];
    const pay = roundCents(Math.min(d.amt, c.amt));
    if (pay >= 0.01) {
      res.push({ fromPersonId: d.id, fromName: d.name, toPersonId: c.id, toName: c.name, amount: pay });
    }
    d.amt = roundCents(d.amt - pay);
    c.amt = roundCents(c.amt - pay);
    if (d.amt < 0.01) i++;
    if (c.amt < 0.01) j++;
  }
  return res;
}

// "Who owes whom": one row per pair of people (or couples) with money actually outstanding between them.
// Each pair is netted first, so Donald owes Eric 50 and Eric owes Donald 100 shows only "Eric pays Donald 50".
// Mirrors LedgerEngine.computePairSettlements.
function pairTransfers(ws, nodes) {
  const out = [];
  for (let i = 0; i < nodes.length; i++) {
    for (let j = i + 1; j < nodes.length; j++) {
      const a = nodes[i], b = nodes[j];
      const net = pairSummary(ws.roster, ws.expenses, a.ids, b.ids).netOwedToFirst;
      if (net >= 0.01) out.push({ fromPersonId: b.primaryId, fromName: b.label, toPersonId: a.primaryId, toName: a.label, amount: roundCents(net) });
      else if (net <= -0.01) out.push({ fromPersonId: a.primaryId, fromName: a.label, toPersonId: b.primaryId, toName: b.label, amount: roundCents(-net) });
    }
  }
  return out.sort((x, y) => y.amount - x.amount);
}

const EXPENSES_FIXED_HEADERS = ['EntryID', 'Date', 'Type', 'Title', 'Category', 'PaidBy', 'OriginalAmount', 'Currency', 'FXRateToBase', 'BaseAmount', 'SplitMode', 'Notes'];
const EXP_PERSON_IDS_ROW = 13;
const EXP_HEADER_ROW = 14;
const EXP_FIRST_DATA_ROW = 15;
const V2_EXP_HEADER_ROW = 1;
const PERSON_RANGE_LAST_COL = 'AZ';
const SETTLEMENT_SLOTS = 10;
const SUMMARY_STAMP = 'SUMMARY';

function buildExpensesHeaderRow(roster) {
  return [...EXPENSES_FIXED_HEADERS, ...roster.map((p) => p.displayName)];
}

// Rows 1-14 of the Expenses tab: title, per-person summary, "who pays whom", PersonIDs, table header.
// Every number is a live formula over the entry rows (row 15 onward). Must match SheetSchemaBuilder.kt.
function buildExpensesTopBlock(tripName, baseCurrency, roster) {
  const firstIdx = 12;
  const width = firstIdx + roster.length;
  const fc = columnLetter(firstIdx);
  const lc = PERSON_RANGE_LAST_COL;
  const d1 = EXP_FIRST_DATA_ROW;
  const rows = Array.from({ length: EXP_PERSON_IDS_ROW }, () => Array(width).fill(''));

  rows[0][0] = `QMAT Trips \u2014 ${tripName}`;
  rows[0][10] = 'Group spend';
  rows[0][11] = `=SUMIFS($J$${d1}:$J,$C$${d1}:$C,"EXPENSE")`;

  const labels = [SUMMARY_STAMP, 'Spend (paid for the group)', 'Personal spend (own share)', 'Payments sent', 'Payments received',
    'Net balance (+ gets back, - owes)', 'Status', 'Owes (working)', 'Is owed (working)', 'Owes, running total (working)', 'Is owed, running total (working)'];
  labels.forEach((label, i) => { rows[1 + i][0] = label; });

  rows[1][5] = 'From';
  rows[1][6] = 'To';
  rows[1][7] = `Amount (${baseCurrency})`;
  rows[1][8] = 'Running total';

  roster.forEach((person, i) => {
    const col = firstIdx + i;
    const c = columnLetter(col);
    rows[1][col] = person.displayName;
    rows[2][col] = `=SUMIFS($J$${d1}:$J,$C$${d1}:$C,"EXPENSE",$F$${d1}:$F,${c}$2)`;
    rows[3][col] = `=SUMIFS(${c}$${d1}:${c},$C$${d1}:$C,"EXPENSE")`;
    rows[4][col] = `=SUMIFS($J$${d1}:$J,$C$${d1}:$C,"PAYMENT",$F$${d1}:$F,${c}$2)`;
    rows[5][col] = `=SUMIFS(${c}$${d1}:${c},$C$${d1}:$C,"PAYMENT")`;
    rows[6][col] = `=ROUND(${c}3-${c}4+${c}5-${c}6,2)`;
    rows[7][col] = `=IF(${c}7>0.005,"Gets back",IF(${c}7<-0.005,"Owes","Settled"))`;
    rows[8][col] = `=MAX(-${c}7,0)`;
    rows[9][col] = `=MAX(${c}7,0)`;
    rows[10][col] = `=IF(${c}9>0,ROUND(SUMIF($${fc}$9:$${lc}$9,">"&${c}9)+SUMIF($${fc}$9:${c}9,${c}9),2),"")`;
    rows[11][col] = `=IF(${c}10>0,ROUND(SUMIF($${fc}$10:$${lc}$10,">"&${c}10)+SUMIF($${fc}$10:${c}10,${c}10),2),"")`;
  });

  const names = `$${fc}$2:$${lc}$2`;
  const owesTotals = `$${fc}$11:$${lc}$11`;
  const owedTotals = `$${fc}$12:$${lc}$12`;
  const allTotals = `$${fc}$11:$${lc}$12`;
  for (let k = 0; k < SETTLEMENT_SLOTS; k++) {
    const r = 3 + k;
    const row = rows[r - 1];
    row[8] = k === 0
      ? `=IF(COUNT(${allTotals})=0,"",MIN(${allTotals}))`
      : `=IF(I${r - 1}="","",IFERROR(SMALL(${allTotals},COUNTIF(${allTotals},"<="&I${r - 1})+1),""))`;
    row[7] = `=IF(I${r}="","",ROUND(I${r}-N(I${r - 1}),2))`;
    const empty = k === 0 ? '"All settled up"' : '""';
    row[5] = `=IF(I${r}="",${empty},IFERROR(INDEX(${names},MATCH(SMALL(${owesTotals},COUNTIF(${owesTotals},"<"&I${r})+1),${owesTotals},0)),""))`;
    row[6] = `=IF(I${r}="","",IFERROR(INDEX(${names},MATCH(SMALL(${owedTotals},COUNTIF(${owedTotals},"<"&I${r})+1),${owedTotals},0)),""))`;
  }

  rows[EXP_PERSON_IDS_ROW - 1][0] = 'PersonIDs';
  roster.forEach((p, i) => { rows[EXP_PERSON_IDS_ROW - 1][firstIdx + i] = p.personId; });
  return [...rows, buildExpensesHeaderRow(roster)];
}

// Everything that moves money directly between two groups of people (a person, or a couple's members):
// expenses one side paid that the other shares in, plus payments between them. Mirrors LedgerEngine.pairSummary.
function pairSummary(roster, entries, firstIds, secondIds) {
  const first = new Set(firstIds), second = new Set(secondIds);
  const lines = [];
  let totalCents = 0;
  entries.forEach((e) => {
    const payerId = resolvePersonId(roster, e.paidByPersonId, e.paidByName);
    if (!payerId) return;
    const alloc = Object.entries(e.allocationsByPersonId || {});
    const sumFor = (set) => alloc.filter(([pid]) => set.has(pid)).reduce((s, [, v]) => s + Math.round(v * 100), 0);
    let cents = 0;
    if (first.has(payerId)) cents = sumFor(second);
    else if (second.has(payerId)) cents = -sumFor(first);
    if (cents !== 0) {
      lines.push({ entry: e, amountOwedToFirst: cents / 100 });
      totalCents += cents;
    }
  });
  lines.sort((a, b) => (b.entry.date || '').localeCompare(a.entry.date || '') || (b.entry.sheetRowNumber || 0) - (a.entry.sheetRowNumber || 0));
  return { netOwedToFirst: totalCents / 100, lines };
}

// Re-prices every entry in one currency to a new rate so one rate per currency fixes them all.
// Allocations keep their proportions and are cent-balanced to the new base amount.
function repriceEntries(entries, code, baseCurrency, newRate) {
  if (!code || code.toUpperCase() === (baseCurrency || '').toUpperCase() || !(newRate > 0)) return entries;
  return entries.map((e) => {
    if ((e.currency || '').toUpperCase() !== code.toUpperCase()) return e;
    const newBase = roundCents(e.originalAmount * newRate);
    const ids = Object.keys(e.allocationsByPersonId || {});
    const oldTotal = ids.reduce((s, id) => s + Math.round(e.allocationsByPersonId[id] * 100), 0);
    const scaled = {};
    if (oldTotal > 0) {
      const target = Math.round(newBase * 100);
      let running = 0;
      ids.forEach((id, i) => {
        const raw = Math.round((target * Math.round(e.allocationsByPersonId[id] * 100)) / oldTotal);
        const v = i === ids.length - 1 ? target - running : raw;
        running += raw;
        scaled[id] = v / 100;
      });
    }
    return { ...e, fxRateToBase: newRate, baseAmount: newBase, allocationsByPersonId: scaled };
  });
}

function buildExpenseSheetRow(entry, roster, rowNum) {
  const base = [
    entry.entryId, dateCell(entry.date), entry.type, entry.title, entry.category, entry.paidByName,
    entry.originalAmount.toFixed(2), entry.currency, String(entry.fxRateToBase),
    `=G${rowNum}*I${rowNum}`, entry.splitMode, entry.notes || ''
  ];
  const benIds = Object.entries(entry.allocationsByPersonId || {}).filter(([, v]) => v > 0).map(([k]) => k);
  roster.forEach((p) => {
    if (entry.type === 'EXPENSE' && entry.splitMode === 'EQUAL' && benIds.includes(p.personId)) {
      const k = benIds.length;
      if (k === 1) base.push(`=IF(ISNUMBER($J${rowNum}), ROUND($J${rowNum}, 2), 0)`);
      else if (p.personId === benIds[0]) base.push(`=IF(ISNUMBER($J${rowNum}), ROUND($J${rowNum}/${k}, 2) + ($J${rowNum} - ROUND($J${rowNum}/${k}, 2)*${k}), 0)`);
      else base.push(`=IF(ISNUMBER($J${rowNum}), ROUND($J${rowNum}/${k}, 2), 0)`);
    } else {
      base.push(((entry.allocationsByPersonId || {})[p.personId] || 0).toFixed(2));
    }
  });
  return base;
}

function buildSettingsRows(summary, currencies, fxHistory, roster) {
  const rows = [
    ['Key', 'Value'],
    ['TripID', summary.tripId],
    ['TripName', summary.tripName],
    ['Destination', summary.destination],
    ['StartDate', dateCell(summary.startDate)],
    ['EndDate', dateCell(summary.endDate)],
    ['BaseCurrency', summary.baseCurrency],
    ['CoverPhotoUrl', summary.coverPhotoUrl],
    ['ActiveCurrencies', currencies.join(',')],
    ['DriveFolderId', summary.driveFolderId],
    ['Status', summary.status],
    [''],
    ['FX_RATES', 'CurrencyCode', 'RateToBase']
  ];
  fxHistory.forEach((r) => rows.push([textCell(r.effectiveTimestamp), r.currencyCode, String(r.rateToBase)]));
  rows.push([''], ['ROSTER', 'DisplayName', 'GroupType', 'LinkedPartnerOf', 'Active']);
  roster.forEach((p) => rows.push([p.personId, p.displayName, p.groupType, p.linkedPartnerOf || '', p.active ? 'TRUE' : 'FALSE']));
  return rows;
}

// --- Data Loaders & Mutators ---
async function connectMasterOrExisting(createNew, urlOrId = '') {
  if (DEMO) { showToast('Not available in the demo.'); return; }
  state.syncStatus = 'syncing';
  render();
  try {
    if (createNew) {
      const created = await createSpreadsheet('QMAT Trips Master', ['Trips_Index']);
      const id = created.spreadsheetId;
      await updateValues(id, "'Trips_Index'!A1:L1", [[
        'TripID', 'TripName', 'Destination', 'StartDate', 'EndDate', 'BaseCurrency',
        'CoverPhotoUrl', 'DriveFolderId', 'ExpensesTabName', 'AgendaTabName', 'SettingsTabName', 'Status'
      ]]);
      state.spreadsheetId = id;
      state.spreadsheetUrl = created.spreadsheetUrl || `https://docs.google.com/spreadsheets/d/${id}/edit`;
      showToast("Created 'QMAT Trips Master' Google Sheet!");
    } else {
      const id = extractSpreadsheetId(urlOrId);
      if (!id) throw new Error('Paste a valid Google Sheet URL.');
      const tabs = await ensureTabsExist(id, ['Trips_Index']);
      if ('Trips_Index' in tabs) {
        const hdr = await getValues(id, "'Trips_Index'!A1:L1");
        if (!hdr.length) {
          await updateValues(id, "'Trips_Index'!A1:L1", [[
            'TripID', 'TripName', 'Destination', 'StartDate', 'EndDate', 'BaseCurrency',
            'CoverPhotoUrl', 'DriveFolderId', 'ExpensesTabName', 'AgendaTabName', 'SettingsTabName', 'Status'
          ]]);
        }
      }
      state.spreadsheetId = id;
      state.spreadsheetUrl = `https://docs.google.com/spreadsheets/d/${id}/edit`;
      showToast('Connected to shared QMAT Sheet!');
    }
    saveStored();
    await refreshAllTrips();
  } catch (err) {
    state.syncStatus = 'error';
    state.syncError = err.message;
    showToast(err.message);
    render();
  }
}


// ---------- Offline queue (v1.0.10) ----------
// Changes are kept on the phone first, shown straight away, and sent to the sheet whenever there is signal.
// Each change remembers the sheet version it started from, so an edit that clashes with someone else's is
// caught at sync time and the person picks which version stays.
const pqMoney = (v) => (Math.round((Number(v) || 0) * 100) / 100).toFixed(2);
function entryFingerprint(e) {
  const allocs = Object.entries(e.allocationsByPersonId || {})
    .filter(([, v]) => v > 0).sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0))
    .map(([k, v]) => `${k}=${pqMoney(v)}`).join(',');
  return [
    e.date, e.type, String(e.title || '').trim(), e.category, e.paidByPersonId, pqMoney(e.originalAmount),
    String(e.currency || '').trim().toUpperCase(), Number(e.fxRateToBase).toFixed(6), pqMoney(e.baseAmount),
    e.splitMode, String(e.notes || '').trim(), allocs
  ].join('|');
}
function pqOverlay(expenses, ops) {
  let result = expenses;
  for (const op of ops) {
    if (op.kind === 'DELETE') result = result.filter((e) => e.entryId !== op.entryId);
    else if (result.some((e) => e.entryId === op.entryId)) result = result.map((e) => (e.entryId === op.entryId ? op.entry : e));
    else result = [...result, op.entry];
  }
  return result;
}
function viewWs(tripId) {
  const ws = state.workspaces[tripId];
  if (!ws) return ws;
  const mine = state.pendingOps.filter((o) => o.tripId === tripId);
  return mine.length ? { ...ws, expenses: pqOverlay(ws.expenses, mine) } : ws;
}
function pqEnqueueSave(ops, tripId, entry, serverEntry, now, opId) {
  const existing = ops.find((o) => o.tripId === tripId && o.entryId === entry.entryId);
  if (existing) return ops.map((o) => (o.opId === existing.opId ? { ...existing, kind: 'SAVE', entry, conflict: null } : o));
  return [...ops, { opId, tripId, kind: 'SAVE', entryId: entry.entryId, entry, baseFingerprint: serverEntry ? entryFingerprint(serverEntry) : null, createdAt: now, conflict: null }];
}
function pqEnqueueDelete(ops, tripId, entry, serverEntry, now, opId) {
  const existing = ops.find((o) => o.tripId === tripId && o.entryId === entry.entryId);
  if (existing) {
    if (existing.baseFingerprint == null) return ops.filter((o) => o.opId !== existing.opId);
    return ops.map((o) => (o.opId === existing.opId ? { ...existing, kind: 'DELETE', entry, conflict: null } : o));
  }
  if (!serverEntry) return ops;
  return [...ops, { opId, tripId, kind: 'DELETE', entryId: entry.entryId, entry, baseFingerprint: entryFingerprint(serverEntry), createdAt: now, conflict: null }];
}
// What to do with a waiting change, given the entry the sheet holds right now (null if absent).
function pqDecide(op, server) {
  if (op.kind === 'SAVE') {
    if (op.baseFingerprint == null) return { type: server ? 'already' : 'apply' };
    if (!server) return { type: 'clash', kind: 'DELETED_ELSEWHERE', theirs: null };
    const fp = entryFingerprint(server);
    if (fp === entryFingerprint(op.entry)) return { type: 'already' };
    if (fp === op.baseFingerprint) return { type: 'apply' };
    return { type: 'clash', kind: 'EDITED_ELSEWHERE', theirs: server };
  }
  if (!server) return { type: 'already' };
  if (entryFingerprint(server) === op.baseFingerprint) return { type: 'apply' };
  return { type: 'clash', kind: 'EDITED_ELSEWHERE', theirs: server };
}
function pqKeepMine(ops, opId) {
  return ops.map((o) => (o.opId === opId ? { ...o, baseFingerprint: o.conflict?.theirs ? entryFingerprint(o.conflict.theirs) : null, conflict: null } : o));
}
function pqRepriceWaiting(ops, tripId, code, baseCurrency, rate) {
  return ops.map((o) => (o.tripId === tripId && o.kind === 'SAVE' ? { ...o, entry: repriceEntries([o.entry], code, baseCurrency, rate)[0] } : o));
}
function pqRebase(ops, tripId, serverEntries) {
  const byId = new Map(serverEntries.map((e) => [e.entryId, e]));
  return ops.map((o) => (o.tripId === tripId && o.baseFingerprint != null && byId.has(o.entryId) ? { ...o, baseFingerprint: entryFingerprint(byId.get(o.entryId)) } : o));
}
const waitingOps = () => state.pendingOps.filter((o) => !o.conflict);
const clashOps = () => state.pendingOps.filter((o) => o.conflict);
function agoLabel(ms) {
  if (!ms) return '';
  const mins = Math.max(0, Math.floor((Date.now() - ms) / 60000));
  if (mins < 1) return 'just now';
  if (mins < 60) return `${mins} min ago`;
  if (mins < 1440) return `${Math.floor(mins / 60)} h ago`;
  return `${Math.floor(mins / 1440)} d ago`;
}

// Writes one entry to the sheet by its EntryID, then checks it landed on the row its formulas point at.
async function writeExpenseEntry(ws, entry) {
  const tab = ws.summary.expensesTabName;
  const rowsA = await getValues(state.spreadsheetId, `'${tab}'!A1:A1000`);
  let matchRow = null;
  for (let i = EXP_FIRST_DATA_ROW - 1; i < rowsA.length; i++) {
    if ((rowsA[i][0] || '').trim() === entry.entryId) { matchRow = i + 1; break; }
  }
  if (matchRow) {
    await updateValues(state.spreadsheetId, `'${tab}'!A${matchRow}`, [buildExpenseSheetRow(entry, ws.roster, matchRow)]);
    return;
  }
  const nextRow = Math.max(rowsA.length + 1, EXP_FIRST_DATA_ROW);
  await appendValues(state.spreadsheetId, `'${tab}'!A${EXP_HEADER_ROW}`, [buildExpenseSheetRow(entry, ws.roster, nextRow)]);
  const verify = await getValues(state.spreadsheetId, `'${tab}'!A${EXP_FIRST_DATA_ROW}:A1000`);
  const fIdx = verify.findIndex((r) => (r[0] || '').trim() === entry.entryId);
  if (fIdx < 0) throw new Error('Read-after-write verification failed.');
  if (EXP_FIRST_DATA_ROW + fIdx !== nextRow) {
    await updateValues(state.spreadsheetId, `'${tab}'!A${EXP_FIRST_DATA_ROW + fIdx}`, [buildExpenseSheetRow(entry, ws.roster, EXP_FIRST_DATA_ROW + fIdx)]);
  }
}

// `ws` must be the sheet's own data (freshly loaded), because the remaining rows are rewritten from it.
async function deleteExpenseRow(ws, entryId) {
  const tab = ws.summary.expensesTabName;
  const map = await getSheetMap(state.spreadsheetId);
  const ids = await getValues(state.spreadsheetId, `'${tab}'!A1:A1000`);
  const idx = ids.findIndex((r) => (r[0] || '').trim() === entryId);
  if (idx < EXP_FIRST_DATA_ROW - 1) return;
  await deleteRow(state.spreadsheetId, map[tab], idx + 1);
  const rem = ws.expenses.filter((x) => x.entryId !== entryId);
  if (rem.length) {
    await updateValues(state.spreadsheetId, `'${tab}'!A${EXP_FIRST_DATA_ROW}`, rem.map((e, i) => buildExpenseSheetRow(e, ws.roster, EXP_FIRST_DATA_ROW + i)));
  }
}

async function sendOp(op) {
  const summary = state.trips.find((t) => t.tripId === op.tripId);
  if (!summary) return { gone: true };
  // Always compare against the sheet as it is right now, never against the phone's older copy.
  const fresh = await loadWorkspace(summary);
  const server = fresh.expenses.find((e) => e.entryId === op.entryId) || null;
  const d = pqDecide(op, server);
  if (d.type === 'apply') {
    if (op.kind === 'SAVE') await writeExpenseEntry(fresh, op.entry);
    else await deleteExpenseRow(fresh, op.entryId);
    return { done: await loadWorkspace(summary) };
  }
  if (d.type === 'already') return { done: fresh };
  return { clash: { kind: d.kind, theirs: d.theirs } };
}

let queueRunning = false;
async function syncPending(successMsg) {
  if (queueRunning || !state.spreadsheetId || !state.session.accessToken) return;
  const todo = waitingOps();
  if (!todo.length) return;
  queueRunning = true;
  state.syncStatus = 'syncing'; render();
  let failure = null, clashes = 0;
  try {
    if (navigator.onLine === false) throw new Error('offline');
    for (const op of todo) {
      const live = state.pendingOps.find((o) => o.opId === op.opId);
      if (!live || live.conflict) continue;
      let res;
      try { res = await sendOp(live); } catch (e) { failure = e; break; }
      if (res.done) {
        const after = res.done;
        state.workspaces[live.tripId] = after;
        const serverNow = after.expenses.find((e) => e.entryId === live.entryId);
        const cur = state.pendingOps.find((o) => o.opId === live.opId);
        if (cur === live) state.pendingOps = state.pendingOps.filter((o) => o.opId !== live.opId);
        // Edited again while it was being sent: keep it, measured against what was just written.
        else if (cur) state.pendingOps = state.pendingOps.map((o) => (o.opId === live.opId ? { ...o, baseFingerprint: serverNow ? entryFingerprint(serverNow) : null } : o));
      } else if (res.clash) {
        clashes++;
        state.pendingOps = state.pendingOps.map((o) => (o.opId === live.opId ? { ...o, conflict: res.clash } : o));
      } else {
        state.pendingOps = state.pendingOps.filter((o) => o.opId !== live.opId);
      }
      saveStored();
    }
  } catch (e) { failure = e; }
  queueRunning = false;

  if (!failure) {
    state.syncStatus = 'synced'; state.syncError = ''; state.lastSyncedAt = Date.now();
    if (clashes) showToast(`Someone else changed ${clashes === 1 ? 'an entry' : 'entries'} you edited. Choose which version to keep.`);
    else if (successMsg) showToast(successMsg);
  } else {
    state.syncStatus = 'error';
    const n = waitingOps().length;
    const saved = n === 1 ? '1 change is' : `${n} changes are`;
    const m = String(failure.message || '');
    state.syncError = /403|permission/i.test(m) ? `You don't have permission to edit this Google Sheet. ${saved} saved on your phone. Ask the sheet owner for edit access.` : '';
    if (successMsg) showToast("Saved on your phone. It will sync when you're back online.");
  }
  saveStored(); render();
  if (!failure && clashes) openConflictModal();
}

function openConflictModal() {
  const op = clashOps()[0];
  if (!op) return;
  const ws = state.workspaces[op.tripId];
  const base = ws?.baseCurrency || op.entry.currency;
  const title = String(op.entry.title || '').trim() || 'this entry';
  let heading, explain, mineLabel, theirsLabel;
  if (op.kind === 'DELETE') {
    heading = `You deleted "${title}", but someone edited it`;
    explain = 'You removed this entry while you had no signal. Since then someone else changed it on the sheet.';
    mineLabel = 'Delete anyway'; theirsLabel = 'Keep it';
  } else if (op.conflict.kind === 'DELETED_ELSEWHERE') {
    heading = `"${title}" was deleted`;
    explain = 'You edited this entry while you had no signal. Someone else has deleted it from the sheet since.';
    mineLabel = 'Add it back'; theirsLabel = 'Leave it deleted';
  } else {
    heading = `Someone else changed "${title}"`;
    explain = 'You edited this entry while you had no signal, and someone else edited it too. Pick the version to keep.';
    mineLabel = 'Keep mine'; theirsLabel = 'Keep theirs';
  }
  const describe = (e) => {
    const names = Object.entries(e.allocationsByPersonId || {}).filter(([, v]) => v > 0).map(([id]) => ws?.roster.find((p) => p.personId === id)?.displayName).filter(Boolean);
    return [
      `<div class="cv-title">${esc(e.title || 'Untitled')}</div>`,
      `<div class="cv-line">${esc(formatMoney(e.baseAmount, base))} on ${esc(e.date)}</div>`,
      `<div class="cv-line">Paid by ${esc(e.paidByName || 'unknown')}</div>`,
      names.length ? `<div class="cv-line">Split: ${esc(names.join(', '))}</div>` : '',
      e.notes ? `<div class="cv-line">Note: ${esc(e.notes)}</div>` : ''
    ].join('');
  };
  const card = (label, inner) => `<div class="conflict-card"><div class="cv-label">${label}</div>${inner}</div>`;
  showModal(`
    <h3>${esc(heading)}</h3>
    <p class="hint" style="margin:0 0 10px;">${esc(explain)}</p>
    ${card('Your version', op.kind === 'DELETE' ? '<div class="cv-title">Deleted</div>' : describe(op.entry))}
    ${card('On the sheet now', op.conflict.theirs ? describe(op.conflict.theirs) : '<div class="cv-title">Deleted</div>')}
    <div class="row-2" style="margin-top:12px;">
      <button class="btn-outline" id="cfTheirs">${esc(theirsLabel)}</button>
      <button class="btn-primary" id="cfMine">${esc(mineLabel)}</button>
    </div>`, () => {
    document.getElementById('cfMine').addEventListener('click', () => {
      state.pendingOps = pqKeepMine(state.pendingOps, op.opId);
      saveStored(); closeModal(); render();
      syncPending('Your version was saved.').then(() => { if (clashOps().length && !document.getElementById('cfMine')) openConflictModal(); });
    });
    document.getElementById('cfTheirs').addEventListener('click', () => {
      state.pendingOps = state.pendingOps.filter((o) => o.opId !== op.opId);
      saveStored(); closeModal(); render();
      showToast('Kept the version on the sheet.');
      if (clashOps().length) openConflictModal();
    });
  });
}

function renderQueueBanner() {
  const waiting = waitingOps().length;
  const clashes = clashOps().length;
  const offline = state.syncStatus === 'error';
  if (!waiting && !clashes && !offline) return '';
  const changes = waiting === 1 ? '1 change' : `${waiting} changes`;
  let text = '', btn = '';
  if (clashes && !waiting && !offline) {
    text = clashes === 1 ? 'An entry you edited was also changed by someone else.' : `${clashes} entries you edited were also changed by someone else.`;
    btn = '<button class="queue-btn" id="reviewConflictBtn">Review</button>';
  } else if (offline) {
    const asOf = state.lastSyncedAt ? ` Showing your trips as of ${agoLabel(state.lastSyncedAt)}.` : '';
    text = state.syncError || (waiting ? `You're offline. ${changes} saved on your phone and will sync when you're back online.${asOf}` : `You're offline.${asOf}`);
    btn = `<button class="queue-btn" id="queueSyncBtn">${waiting ? 'Sync now' : 'Retry'}</button>`;
  } else if (state.syncStatus === 'syncing') {
    text = `Sending ${changes} to the sheet...`;
  } else {
    text = `${changes} waiting to sync.`;
    btn = '<button class="queue-btn" id="queueSyncBtn">Sync now</button>';
  }
  return `<div class="queue-banner"><span>${esc(text)}</span>${btn}</div>`;
}
function bindQueueBanner() {
  document.getElementById('queueSyncBtn')?.addEventListener('click', async () => {
    if (navigator.onLine === false) { showToast("You're offline. Your changes are saved on your phone."); return; }
    if (Date.now() >= state.session.expiresAt) {
      try { await signInWithGoogle(''); } catch (e) { showToast(e.message); return; }
    }
    refreshAllTrips();
  });
  document.getElementById('reviewConflictBtn')?.addEventListener('click', openConflictModal);
}

async function refreshAllTrips() {
  if (!state.spreadsheetId) return;
  state.syncStatus = 'syncing';
  render();
  try {
    const rows = await getValues(state.spreadsheetId, "'Trips_Index'!A2:L200");
    const trips = rows.map((r) => {
      const tripId = (r[0] || '').trim();
      const tripName = (r[1] || '').trim();
      if (!tripId || !tripName) return null;
      const expTab = r[8] || defaultTabName(tripName, 'Expenses');
      return {
        tripId, tripName, destination: r[2] || '', startDate: normalizeDate(r[3]), endDate: normalizeDate(r[4]),
        baseCurrency: r[5] || 'USD', coverPhotoUrl: r[6] || '', driveFolderId: r[7] || '',
        expensesTabName: expTab,
        agendaTabName: r[9] || siblingTabName(expTab, 'Agenda'),
        settingsTabName: r[10] || siblingTabName(expTab, 'Settings'),
        photosTabName: siblingTabName(expTab, 'Photos'),
        status: (r[11] || 'Active').toLowerCase() === 'archived' ? 'Archived' : 'Active'
      };
    }).filter(Boolean);

    const todayStr = new Date().toISOString().slice(0, 10);
    trips.sort((a, b) => {
      const aAct = a.status === 'Active' && a.endDate >= todayStr ? 1 : 0;
      const bAct = b.status === 'Active' && b.endDate >= todayStr ? 1 : 0;
      if (aAct !== bAct) return bAct - aAct;
      return (a.startDate || '').localeCompare(b.startDate || '');
    });

    const workspaces = {};
    for (const t of trips) {
      try {
        workspaces[t.tripId] = await loadWorkspace(t);
      } catch (_) {
        if (state.workspaces[t.tripId]) workspaces[t.tripId] = state.workspaces[t.tripId];
      }
    }
    state.trips = trips.map((t) => (workspaces[t.tripId] ? { ...t, startDate: workspaces[t.tripId].summary.startDate, endDate: workspaces[t.tripId].summary.endDate } : t));
    state.workspaces = workspaces;
    state.syncStatus = 'synced';
    state.syncError = '';
    state.lastSyncedAt = Date.now();
    saveStored();
  } catch (err) {
    state.syncStatus = 'error';
    state.syncError = '';
    // The banner already says "You're offline", so only unusual errors get a pop-up.
    if (!/failed to fetch|networkerror|load failed|network request failed|offline/i.test(String(err.message))) showToast(err.message);
  }
  render();
  if (state.syncStatus === 'synced') {
    await syncPending();
    if (clashOps().length) openConflictModal();
  }
}

async function loadWorkspace(summary) {
  const existingTabs = await getSheetMap(state.spreadsheetId);
  const required = [summary.settingsTabName, summary.expensesTabName, summary.agendaTabName, summary.photosTabName];
  const tabIds = required.every((t) => t in existingTabs) ? existingTabs : await ensureTabsExist(state.spreadsheetId, required);
  let [sRows, eRows, aRows, pRows] = await Promise.all([
    getValues(state.spreadsheetId, `'${summary.settingsTabName}'!A1:F200`),
    getValues(state.spreadsheetId, `'${summary.expensesTabName}'!A1:AZ1000`),
    getValues(state.spreadsheetId, `'${summary.agendaTabName}'!A1:AZ200`),
    getValues(state.spreadsheetId, `'${summary.photosTabName}'!A2:H1000`)
  ]);

  // Parse settings
  const kv = {}, fxRateHistory = [], roster = [];
  let sec = 'META';
  sRows.forEach((row) => {
    const c0 = (row[0] || '').trim();
    if (!c0) return;
    if (c0 === 'Key') { sec = 'META'; return; }
    if (c0 === 'FX_RATES') { sec = 'FX'; return; }
    if (c0 === 'ROSTER') { sec = 'ROSTER'; return; }
    if (sec === 'META') kv[c0] = (row[1] || '').trim();
    if (sec === 'FX' && row[1] && !isNaN(Number(row[2]))) {
      fxRateHistory.push({ effectiveTimestamp: c0, currencyCode: row[1].trim().toUpperCase(), rateToBase: Number(row[2]) });
    }
    if (sec === 'ROSTER' && row[1]) {
      roster.push({
        personId: c0, displayName: row[1].trim(),
        groupType: (row[2] || '').toLowerCase() === 'partner' ? 'Partner' : 'Core',
        linkedPartnerOf: (row[3] || '').trim(),
        active: (row[4] || 'TRUE').toUpperCase() !== 'FALSE'
      });
    }
  });
  const baseCurrency = kv.BaseCurrency || summary.baseCurrency || 'USD';
  const activeCurrencies = (kv.ActiveCurrencies || `${baseCurrency},EUR`).split(',').map((s) => s.trim().toUpperCase()).filter(Boolean);
  const updatedSummary = {
    ...summary,
    tripName: kv.TripName || summary.tripName,
    destination: kv.Destination || summary.destination,
    startDate: normalizeDate(kv.StartDate) || summary.startDate,
    endDate: normalizeDate(kv.EndDate) || summary.endDate,
    baseCurrency,
    coverPhotoUrl: kv.CoverPhotoUrl || summary.coverPhotoUrl,
    driveFolderId: kv.DriveFolderId || summary.driveFolderId,
    status: kv.Status || summary.status
  };
  const finalRoster = roster.length ? roster : [...PRESET_CORE];

  // Expenses: summary and "who pays whom" on top, PersonIDs on row 13, table header on row 14, entries from row 15.
  // v1.0.7/1.0.8 briefly moved the table to row 1 with a separate Balances tab; those trips are put back here.
  const a1 = ((eRows[0] || [])[0] || '').trim();
  const hdr14 = ((eRows[EXP_HEADER_ROW - 1] || [])[0] || '').trim();
  let needsTidy = false;
  let expenses;
  const writeTop = async () => {
    await clearRange(state.spreadsheetId, `'${summary.expensesTabName}'!A1:AZ${EXP_PERSON_IDS_ROW}`);
    await updateValues(state.spreadsheetId, `'${summary.expensesTabName}'!A1`, buildExpensesTopBlock(updatedSummary.tripName, baseCurrency, finalRoster));
  };
  if (a1 === 'EntryID') {
    const v2 = parseExpenseRows(eRows, finalRoster, V2_EXP_HEADER_ROW - 1, null, baseCurrency);
    const grid = [...buildExpensesTopBlock(updatedSummary.tripName, baseCurrency, finalRoster), ...v2.map((e, i) => buildExpenseSheetRow(e, finalRoster, EXP_FIRST_DATA_ROW + i))];
    await clearRange(state.spreadsheetId, `'${summary.expensesTabName}'!A1:AZ1000`);
    await updateValues(state.spreadsheetId, `'${summary.expensesTabName}'!A1`, grid);
    const balId = tabIds[siblingTabName(summary.expensesTabName, 'Balances')];
    if (balId != null) { try { await deleteSheetTab(state.spreadsheetId, balId); } catch (_) {} }
    eRows = await getValues(state.spreadsheetId, `'${summary.expensesTabName}'!A1:AZ1000`);
    expenses = parseExpenseRows(eRows, finalRoster, EXP_HEADER_ROW - 1, EXP_PERSON_IDS_ROW - 1, baseCurrency);
    needsTidy = true;
  } else if (hdr14 === 'EntryID' || a1.startsWith('QMAT Trips')) {
    expenses = parseExpenseRows(eRows, finalRoster, EXP_HEADER_ROW - 1, EXP_PERSON_IDS_ROW - 1, baseCurrency);
    if (((eRows[1] || [])[0] || '').trim() !== SUMMARY_STAMP) {
      await writeTop();
      needsTidy = true;
    }
  } else if (eRows.every((row) => row.every((c) => !String(c).trim()))) {
    await writeTop();
    expenses = [];
    needsTidy = true;
  } else {
    throw new Error(`The '${summary.expensesTabName}' tab does not look like a QMAT Trips expenses tab.`);
  }
  if (needsTidy) await formatTripTabsQuietly(updatedSummary, finalRoster, sRows);

  // Parse agenda
  const agendaDays = parseAgendaRows(aRows, updatedSummary.startDate);

  // Parse photos
  const photos = pRows.map((row) => {
    if (!row[0] || !row[6]) return null;
    return {
      photoId: row[0], uploadedAt: String(row[1] || '').replace(/^'/, ''), uploadedBy: row[2] || '',
      dayDate: normalizeDate(row[3]), caption: row[4] || '', driveFileId: row[5] || '',
      imageUrl: row[6], mimeType: row[7] || 'image/jpeg'
    };
  }).filter(Boolean);

  const range = agendaDateRange(agendaDays);
  const tripSummary = range ? { ...updatedSummary, startDate: range[0], endDate: range[1] } : updatedSummary;
  return { summary: tripSummary, baseCurrency, activeCurrencies, fxRateHistory, roster: finalRoster, expenses, agendaDays, photos };
}

// --- Agenda tab: Date, Day, Location, Activities, Accommodations, Notes, Cover Image URL ---
// Columns are found by heading, so a planning sheet pasted in (title row first, "Days"/"Activity" headings, dates
// like 3/20) reads the same way, and rows added in the sheet become days in the app.
const AGENDA_HEADERS = ['Date', 'Day', 'Location', 'Activities', 'Accommodations', 'Notes', 'Cover Image URL'];
const AGENDA_FIELDS = ['date', 'day', 'location', 'activities', 'accommodations', 'notes', 'cover'];
const AGENDA_ALIASES = {
  date: ['date', 'days'],
  day: ['day', 'daynumber', 'day number', '#'],
  location: ['location', 'locations', 'place', 'daytitle'],
  activities: ['activities', 'activity', 'sharedplan', 'plan'],
  accommodations: ['accommodations', 'accomodations', 'accommodation', 'accomodation', 'lodging', 'stay'],
  notes: ['notes', 'note', 'linksandnotes'],
  cover: ['cover image url', 'coverimageurl', 'cover image', 'daybannerimageurl']
};

function agendaLocate(rows) {
  for (let r = 0; r < Math.min(rows.length, 6); r++) {
    const headers = (rows[r] || []).map((h) => String(h == null ? '' : h));
    const cols = {};
    const used = new Set();
    for (const f of AGENDA_FIELDS) {
      for (const alias of AGENDA_ALIASES[f]) {
        const idx = headers.findIndex((h) => h.trim().toLowerCase() === alias);
        if (idx >= 0 && !used.has(idx)) { cols[f] = idx; used.add(idx); break; }
      }
    }
    if (cols.date != null && (cols.location != null || cols.activities != null)) return { headerRow: r, headers, cols };
  }
  return null;
}

function agendaParseDate(raw, tripStart) {
  const n = normalizeDate(raw);
  if (/^\d{4}-\d{2}-\d{2}$/.test(n)) return n;
  const m = String(raw == null ? '' : raw).trim().replace(/^'/, '').trim().match(/^(\d{1,2})\/(\d{1,2})$/);
  if (!m) return null;
  const start = /^\d{4}-\d{2}-\d{2}$/.test(tripStart || '') ? new Date(`${tripStart}T00:00:00Z`) : new Date();
  const month = +m[1], dom = +m[2];
  let year = start.getUTCFullYear();
  let d = new Date(Date.UTC(year, month - 1, dom));
  if (d.getUTCMonth() !== month - 1 || d.getUTCDate() !== dom) return null;
  const cutoff = new Date(start); cutoff.setUTCMonth(cutoff.getUTCMonth() - 6);
  if (d < cutoff) d = new Date(Date.UTC(year + 1, month - 1, dom));
  return d.toISOString().slice(0, 10);
}

function parseAgendaRows(rows, tripStart) {
  const layout = agendaLocate(rows);
  if (!layout) return [];
  const c = layout.cols;
  const cell = (row, f) => (c[f] != null && row[c[f]] != null ? String(row[c[f]]).trim() : '');
  const found = [];
  for (let r = layout.headerRow + 1; r < rows.length; r++) {
    const row = rows[r] || [];
    const dateCellRaw = cell(row, 'date');
    if (!dateCellRaw) continue;
    const date = agendaParseDate(dateCellRaw, tripStart);
    if (!date) continue;
    let location = cell(row, 'location');
    if (/^day\s*\d+$/i.test(location)) location = ''; // an old tab's default "Day 3" title is not a place
    found.push({
      date, dayNumber: 0, location, activities: cell(row, 'activities'), accommodations: cell(row, 'accommodations'),
      notes: cell(row, 'notes'), coverImageUrl: cell(row, 'cover'), sheetRowNumber: r + 1
    });
  }
  const seen = new Set();
  return found.filter((d) => (seen.has(d.date) ? false : (seen.add(d.date), true)))
    .sort((a, b) => a.date.localeCompare(b.date)).map((d, i) => ({ ...d, dayNumber: i + 1 }));
}

function agendaInitialRows(startDate, endDate) {
  return [AGENDA_HEADERS, ...enumerateDays(startDate, endDate).map((d, i) => [dateCell(d), String(i + 1), '', '', '', '', ''])];
}

function colLetters(index) {
  let n = index + 1, out = '';
  while (n > 0) { const rem = (n - 1) % 26; out = String.fromCharCode(65 + rem) + out; n = Math.floor((n - 1) / 26); }
  return out;
}

// Only the columns the app owns are written, so anything else kept beside them is left alone.
function agendaCellWrites(layout, rowNumber, day, includeDate) {
  const cols = { ...layout.cols };
  const writes = [];
  let next = layout.headers.length;
  for (const f of ['location', 'activities', 'accommodations', 'notes', 'cover']) {
    if (cols[f] == null) { cols[f] = next; writes.push({ column: next, row: layout.headerRow + 1, value: AGENDA_HEADERS[AGENDA_FIELDS.indexOf(f)] }); next++; }
  }
  const put = (f, v) => { if (cols[f] != null) writes.push({ column: cols[f], row: rowNumber, value: v }); };
  if (includeDate) { put('date', dateCell(day.date)); put('day', String(day.dayNumber)); }
  put('location', day.location || ''); put('activities', day.activities || ''); put('accommodations', day.accommodations || '');
  put('notes', day.notes || ''); put('cover', day.coverImageUrl || '');
  return writes;
}

// "Flight / Tokyo" -> ["Flight", "Tokyo"]. Splits on / ; & , and new lines, but never inside brackets.
function locationList(raw) {
  const parts = []; let cur = ''; let depth = 0;
  for (const ch of String(raw || '')) {
    if (ch === '(') { depth++; cur += ch; }
    else if (ch === ')') { if (depth > 0) depth--; cur += ch; }
    else if (depth === 0 && '/;&,\n\r'.includes(ch)) { parts.push(cur); cur = ''; }
    else cur += ch;
  }
  parts.push(cur);
  const seen = new Set();
  return parts.map((p) => p.trim()).filter((p) => p && !seen.has(p.toLowerCase()) && seen.add(p.toLowerCase()));
}

// "A", "A & B", "A, B, & C"
function formatLocations(raw) {
  const l = locationList(raw);
  if (l.length === 0) return '';
  if (l.length === 1) return l[0];
  if (l.length === 2) return `${l[0]} & ${l[1]}`;
  return `${l.slice(0, -1).join(', ')}, & ${l[l.length - 1]}`;
}

// The Agenda tab decides which days a trip has; ignore a range long enough to be a mistyped year.
function agendaDateRange(days) {
  if (!days.length) return null;
  const first = days[0].date, last = days[days.length - 1].date;
  const span = (new Date(`${last}T00:00:00Z`) - new Date(`${first}T00:00:00Z`)) / 86400000;
  return span >= 0 && span <= 120 ? [first, last] : null;
}

function parseExpenseRows(eRows, roster, headerIdx, idIdx, baseCurrency) {
  const expenses = [];
  if (eRows.length <= headerIdx + 1) return expenses;
  const idRow = idIdx != null ? (eRows[idIdx] || []) : [];
  const hdrRow = eRows[headerIdx] || [];
  const colToPid = {};
  const maxC = Math.max(idRow.length, hdrRow.length);
  for (let c = 12; c < maxC; c++) {
    const pid = (idRow[c] || '').trim();
    const nm = (hdrRow[c] || '').trim();
    const found = (pid && roster.find((p) => p.personId === pid)) || roster.find((p) => p.displayName === nm);
    if (found) colToPid[c] = found.personId;
  }
  for (let r = headerIdx + 1; r < eRows.length; r++) {
    const row = eRows[r];
    const entryId = (row[0] || '').trim();
    if (!entryId) continue;
    const paidByName = (row[5] || '').trim();
    const orig = Number(row[6]) || 0;
    const fx = Number(row[8]) || 1;
    const base = row[9] !== '' && !isNaN(Number(row[9])) ? Number(row[9]) : roundCents(orig * fx);
    const alloc = {};
    Object.entries(colToPid).forEach(([c, pid]) => {
      const v = Number(row[c]) || 0;
      if (v > 0) alloc[pid] = roundCents(v);
    });
    expenses.push({
      entryId, date: normalizeDate(row[1]), type: (row[2] || 'EXPENSE').toUpperCase(),
      title: row[3] || '', category: row[4] || 'Other',
      paidByPersonId: resolvePersonId(roster, '', paidByName) || '',
      paidByName, originalAmount: orig, currency: row[7] || baseCurrency,
      fxRateToBase: fx, baseAmount: roundCents(base),
      splitMode: row[10] || 'EQUAL', notes: row[11] || '',
      allocationsByPersonId: alloc, sheetRowNumber: r + 1
    });
  }
  return expenses;
}

// --- Rendering & UI ---
function render() {
  const app = document.getElementById('app');
  if (!state.session.accessToken || !state.spreadsheetId) {
    app.innerHTML = renderOnboarding();
    bindOnboarding();
    return;
  }
  if (state.activeTripId && state.workspaces[state.activeTripId]) {
    const view = viewWs(state.activeTripId);
    app.innerHTML = renderWorkspace(view);
    bindWorkspace(view);
    return;
  }
  app.innerHTML = renderTripHub();
  bindTripHub();
}

// ---------- v1.0.8 design helpers ----------
const ICONS = {
  food: 'M11 9H9V2H7v7H5V2H3v7c0 2.12 1.66 3.84 3.75 3.97V22h2.5v-9.03C11.34 12.84 13 11.12 13 9V2h-2v7zm5-3v8h2.5v8H21V2c-2.76 0-5 2.24-5 4z',
  flights: 'M21 16v-2l-8-5V3.5c0-.83-.67-1.5-1.5-1.5S10 2.67 10 3.5V9l-8 5v2l8-2.5V19l-2 1.5V22l3.5-1 3.5 1v-1.5L13 19v-5.5l8 2.5z',
  lodging: 'M7 13c1.66 0 3-1.34 3-3S8.66 7 7 7s-3 1.34-3 3 1.34 3 3 3zm12-6h-8v7H3V5H1v15h2v-3h18v3h2v-9c0-2.21-1.79-4-4-4z',
  transit: 'M18.92 6.01C18.72 5.42 18.16 5 17.5 5h-11c-.66 0-1.21.42-1.42 1.01L3 12v8c0 .55.45 1 1 1h1c.55 0 1-.45 1-1v-1h12v1c0 .55.45 1 1 1h1c.55 0 1-.45 1-1v-8l-2.08-5.99zM6.5 16c-.83 0-1.5-.67-1.5-1.5S5.67 13 6.5 13s1.5.67 1.5 1.5S7.33 16 6.5 16zm11 0c-.83 0-1.5-.67-1.5-1.5s.67-1.5 1.5-1.5 1.5.67 1.5 1.5-.67 1.5-1.5 1.5zM5 11l1.5-4.5h11L19 11H5z',
  activities: 'M12 17.27L18.18 21l-1.64-7.03L22 9.24l-7.19-.61L12 2 9.19 8.63 2 9.24l5.46 4.73L5.82 21z',
  drinks: 'M21 5V3H3v2l8 9v5H6v2h12v-2h-5v-5l8-9zM7.43 7L5.66 5h12.69l-1.78 2H7.43z',
  receipt: 'M18 17H6v-2h12v2zm0-4H6v-2h12v2zm0-4H6V7h12v2zM3 22l1.5-1.5L6 22l1.5-1.5L9 22l1.5-1.5L12 22l1.5-1.5L15 22l1.5-1.5L18 22l1.5-1.5L21 22V2l-1.5 1.5L18 2l-1.5 1.5L15 2l-1.5 1.5L12 2l-1.5 1.5L9 2 7.5 3.5 6 2 4.5 3.5 3 2v20z',
  payment: 'M6.99 11L3 15l3.99 4v-3H14v-2H6.99v-3zM21 9l-3.99-4v3H10v2h7.01v3L21 9z',
  calendar: 'M19 4h-1V2h-2v2H8V2H6v2H5c-1.11 0-1.99.9-1.99 2L3 20c0 1.1.89 2 2 2h14c1.1 0 2-.9 2-2V6c0-1.1-.9-2-2-2zm0 16H5V10h14v10zm0-12H5V6h14v2z',
  photo: 'M21 19V5c0-1.1-.9-2-2-2H5c-1.1 0-2 .9-2 2v14c0 1.1.9 2 2 2h14c1.1 0 2-.9 2-2zM8.5 13.5l2.5 3.01L14.5 12l4.5 6H5l3.5-4.5z',
  tune: 'M3 17v2h6v-2H3zM3 5v2h10V5H3zm10 16v-2h8v-2h-8v-2h-2v6h2zM7 9v2H3v2h4v2h2V9H7zm14 4v-2H11v2h10zm-6-4h2V7h4V5h-4V3h-2v6z',
  back: 'M20 11H7.83l5.59-5.59L12 4l-8 8 8 8 1.41-1.41L7.83 13H20v-2z',
  download: 'M5 20h14v-2H5v2zM19 9h-4V3H9v6H5l7 7 7-7z',
  sync: 'M12 4V1L8 5l4 4V6c3.31 0 6 2.69 6 6 0 1.01-.25 1.97-.7 2.8l1.46 1.46C19.54 15.03 20 13.57 20 12c0-4.42-3.58-8-8-8zm0 14c-3.31 0-6-2.69-6-6 0-1.01.25-1.97.7-2.8L5.24 7.74C4.46 8.97 4 10.43 4 12c0 4.42 3.58 8 8 8v3l4-4-4-4v3z',
  cloudok: 'M19.35 10.04C18.67 6.59 15.64 4 12 4 9.11 4 6.6 5.64 5.35 8.04 2.34 8.36 0 10.91 0 14c0 3.31 2.69 6 6 6h13c2.76 0 5-2.24 5-5 0-2.64-2.05-4.78-4.65-4.96zM10 17l-3.5-3.5 1.41-1.41L10 14.17 15.59 8.58 17 10l-7 7z',
  plus: 'M19 13h-6v6h-2v-6H5v-2h6V5h2v6h6v2z',
  cloudoff: 'M19.35 10.04C18.67 6.59 15.64 4 12 4c-1.48 0-2.85.43-4.01 1.17l1.46 1.46C10.21 6.23 11.08 6 12 6c3.04 0 5.5 2.46 5.5 5.5v.5H19c1.66 0 3 1.34 3 3 0 1.13-.64 2.11-1.56 2.62l1.45 1.45C23.16 18.16 24 16.68 24 15c0-2.64-2.05-4.78-4.65-4.96zM3 5.27l2.75 2.74C2.56 8.15 0 10.77 0 14c0 3.31 2.69 6 6 6h11.73l2 2L21 20.73 4.27 4 3 5.27zM7.73 10l8 8H6c-2.21 0-4-1.79-4-4s1.79-4 4-4h1.73z',
  addphoto: 'M3 4V1h2v3h3v2H5v3H3V6H0V4h3zm3 6V7h3V4h7l1.83 2H21c1.1 0 2 .9 2 2v12c0 1.1-.9 2-2 2H5c-1.1 0-2-.9-2-2V10h3zm7 9c2.76 0 5-2.24 5-5s-2.24-5-5-5-5 2.24-5 5 2.24 5 5 5zm-3.2-5c0 1.77 1.43 3.2 3.2 3.2s3.2-1.43 3.2-3.2-1.43-3.2-3.2-3.2-3.2 1.43-3.2 3.2z',
  edit: 'M3 17.25V21h3.75L17.81 9.94l-3.75-3.75L3 17.25zM20.71 7.04c.39-.39.39-1.02 0-1.41l-2.34-2.34c-.39-.39-1.02-.39-1.41 0l-1.83 1.83 3.75 3.75 1.83-1.83z',
  trash: 'M6 19c0 1.1.9 2 2 2h8c1.1 0 2-.9 2-2V7H6v12zM19 4h-3.5l-1-1h-5l-1 1H5v2h14V4z',
  share: 'M18 16.08c-.76 0-1.44.3-1.96.77L8.91 12.7c.05-.23.09-.46.09-.7s-.04-.47-.09-.7l7.05-4.11c.54.5 1.25.81 2.04.81 1.66 0 3-1.34 3-3s-1.34-3-3-3-3 1.34-3 3c0 .24.04.47.09.7L8.04 9.81C7.5 9.31 6.79 9 6 9c-1.66 0-3 1.34-3 3s1.34 3 3 3c.79 0 1.5-.31 2.04-.81l7.12 4.16c-.05.21-.08.43-.08.65 0 1.61 1.31 2.92 2.92 2.92s2.92-1.31 2.92-2.92-1.31-2.92-2.92-2.92z',
  filter: 'M10 18h4v-2h-4v2zM3 6v2h18V6H3zm3 7h12v-2H6v2z',
  info: 'M12 2C6.48 2 2 6.48 2 12s4.48 10 10 10 10-4.48 10-10S17.52 2 12 2zm1 15h-2v-6h2v6zm0-8h-2V7h2v2z',
  checkcircle: 'M12 2C6.48 2 2 6.48 2 12s4.48 10 10 10 10-4.48 10-10S17.52 2 12 2zm-2 15l-5-5 1.41-1.41L10 14.17l7.59-7.59L19 8l-9 9z',
  settings: 'M19.14 12.94c.04-.3.06-.61.06-.94 0-.32-.02-.64-.07-.94l2.03-1.58c.18-.14.23-.41.12-.61l-1.92-3.32c-.12-.22-.37-.29-.59-.22l-2.39.96c-.5-.38-1.03-.7-1.62-.94l-.36-2.54c-.04-.24-.24-.41-.48-.41h-3.84c-.24 0-.43.17-.47.41l-.36 2.54c-.59.24-1.13.57-1.62.94l-2.39-.96c-.22-.08-.47 0-.59.22L2.74 8.87c-.12.21-.08.47.12.61l2.03 1.58c-.05.3-.09.63-.09.94s.02.64.07.94l-2.03 1.58c-.18.14-.23.41-.12.61l1.92 3.32c.12.22.37.29.59.22l2.39-.96c.5.38 1.03.7 1.62.94l.36 2.54c.05.24.24.41.48.41h3.84c.24 0 .44-.17.47-.41l.36-2.54c.59-.24 1.13-.56 1.62-.94l2.39.96c.22.08.47 0 .59-.22l1.92-3.32c.12-.22.07-.47-.12-.61l-2.01-1.58zM12 15.6c-1.98 0-3.6-1.62-3.6-3.6s1.62-3.6 3.6-3.6 3.6 1.62 3.6 3.6-1.62 3.6-3.6 3.6z',
};
function icon(name) {
  return `<svg viewBox="0 0 24 24" fill="currentColor" aria-hidden="true"><path d="${ICONS[name] || ICONS.receipt}"/></svg>`;
}
const AVATAR_COLORS = ['#1F5FD6', '#0E8A7D', '#7C4DCC', '#C2410C', '#B3366B', '#4D7C0F', '#0F6E9E', '#A16207'];
let avatarPalette = null;
function avatarColor(name) {
  if (!avatarPalette) {
    const cs = getComputedStyle(document.documentElement);
    const fromTokens = AVATAR_COLORS.map((_, i) => cs.getPropertyValue(`--avatar-${i + 1}`).trim());
    // Use the Android palette from tokens.css when every colour is there, otherwise the built-in list
    avatarPalette = fromTokens.every(Boolean) ? fromTokens : AVATAR_COLORS;
  }
  let h = 0;
  for (const c of String(name)) h = (h * 31 + c.charCodeAt(0)) >>> 0;
  return avatarPalette[h % avatarPalette.length];
}
function avatar(name, size = '') {
  const n = String(name || '?').trim() || '?';
  return `<span class="avatar ${size}" style="background:${avatarColor(n)}" title="${esc(n)}">${esc(n.charAt(0).toUpperCase())}</span>`;
}
function avatarStack(names, max = 5) {
  const shown = names.slice(0, max);
  const extra = names.length - shown.length;
  return `<span class="avatar-stack">${shown.map((n) => avatar(n, 'sm')).join('')}${extra > 0 ? `<span class="avatar sm avatar-more">+${extra}</span>` : ''}</span>`;
}
function plural(n, one, many) { return `${n} ${n === 1 ? one : many}`; }
function todayIso() {
  const d = new Date();
  return [d.getFullYear(), String(d.getMonth() + 1).padStart(2, '0'), String(d.getDate()).padStart(2, '0')].join('-');
}
function tripStatusLabel(t) {
  if (!t.startDate) return '';
  const today = todayIso();
  const end = t.endDate || t.startDate;
  if (today > end) return 'Past trip';
  if (today >= t.startDate) return 'Happening now';
  const days = Math.round((new Date(t.startDate + 'T00:00:00') - new Date(today + 'T00:00:00')) / 86400000);
  return days === 1 ? 'Tomorrow' : `In ${days} days`;
}
function categoryIconName(cat) {
  const c = String(cat || '').toLowerCase();
  return ['food', 'flights', 'lodging', 'transit', 'activities', 'drinks'].includes(c) ? c : 'receipt';
}

function renderSyncPill() {
  if (state.syncStatus === 'error') return `<button class="sync-pill sync-err" id="syncBtn" aria-label="Offline. Tap to reconnect">${icon('cloudoff')}<span>Reconnect</span></button>`;
  const busy = state.syncStatus === 'syncing';
  return `<button class="sync-pill ${busy ? 'sync-busy' : 'sync-ok'}" id="syncBtn" aria-label="${busy ? 'Syncing' : 'Synced. Tap to refresh'}">${icon(busy ? 'sync' : 'cloudok')}<span>${busy ? 'Syncing…' : 'Synced'}</span></button>`;
}

function renderInstallBanner() {
  if (!isIosSafariBrowser() || state.dismissedInstallBanner) return '';
  return `<div class="banner-install">
    <span><strong>Make this an iPhone App:</strong> Tap Share &#x2191; &rarr; <strong>Add to Home Screen</strong></span>
    <button id="dismissInstallBtn">Got it</button>
  </div>`;
}

function renderOnboarding() {
  const signedIn = Boolean(state.session.accessToken && Date.now() < state.session.expiresAt);
  return `
    ${renderInstallBanner()}
    <div class="welcome-hero">
      <div class="logo-plate"><img src="../qmat-trips-lockup.png" alt="QMAT Trips" /></div>
      <h1>Trips with your people, sorted.</h1>
      <p>Split costs, plan each day and share photos in one place.</p>
    </div>
    <div class="container" style="padding-top:8px;">
      <div class="feature-row">
        <div class="feature"><span class="cat-icon">${icon('receipt')}</span><strong>Split costs</strong>Know who owes who</div>
        <div class="feature"><span class="cat-icon">${icon('calendar')}</span><strong>Plan days</strong>One shared itinerary</div>
        <div class="feature"><span class="cat-icon">${icon('photo')}</span><strong>Share photos</strong>One group album</div>
      </div>

      <div class="section-label">1 &middot; Sign in</div>
      <div class="card">
        <p class="muted" style="margin:0 0 12px;">Use your Google account. The app only touches the group sheet and the photo folder it creates.</p>
        ${signedIn
          ? `<div class="pill pill-green" style="display:block; padding:10px 12px; margin-bottom:8px;">Signed in as ${esc(state.session.displayName)} (${esc(state.session.email)})</div>
             <button class="btn-outline" id="switchGoogleBtn">Switch Google account</button>`
          : `<button class="btn-primary" id="googleSignInBtn">Sign in with Google</button>`}
      </div>

      <div class="section-label">2 &middot; Connect your group</div>
      <div class="card">
        <div class="field">
          <label>Paste the shared sheet link</label>
          <input id="sheetUrlInput" type="url" placeholder="https://docs.google.com/spreadsheets/d/..." ${signedIn ? '' : 'disabled'} />
        </div>
        <button class="btn-primary" id="joinSheetBtn" ${signedIn ? '' : 'disabled'}>Join group sheet</button>
        <div style="text-align:center; margin:12px 0; font-size:12px; color:var(--muted); font-weight:600;">OR</div>
        <button class="btn-outline" id="createMasterBtn" ${signedIn ? '' : 'disabled'}>Start a new group sheet</button>
      </div>
    </div>`;
}

function bindOnboarding() {
  document.getElementById('dismissInstallBtn')?.addEventListener('click', () => { state.dismissedInstallBanner = true; saveStored(); render(); });
  document.getElementById('googleSignInBtn')?.addEventListener('click', async () => {
    try { await signInWithGoogle('select_account'); showToast(`Signed in as ${state.session.displayName}`); render(); }
    catch (e) { showToast(e.message); }
  });
  document.getElementById('switchGoogleBtn')?.addEventListener('click', async () => {
    try { await signInWithGoogle('select_account'); render(); }
    catch (e) { showToast(e.message); }
  });
  document.getElementById('joinSheetBtn')?.addEventListener('click', () => {
    const val = document.getElementById('sheetUrlInput').value;
    connectMasterOrExisting(false, val);
  });
  document.getElementById('createMasterBtn')?.addEventListener('click', () => connectMasterOrExisting(true));
}

function renderTripHub() {
  const me = state.selectedIdentity;
  return `
    ${renderInstallBanner()}
    <div class="topbar">
      <div class="brand">
        <img src="../qmat-trips-lockup.png" alt="QMAT" />
        <div class="brand-title">QMAT Trips</div>
      </div>
      <div style="display:flex; gap:4px; align-items:center;">
        ${renderSyncPill()}
        <button class="icon-btn" id="globalSettingsBtn" aria-label="Account and sheet">${icon('settings')}</button>
        <button class="btn-text" style="padding:0 0 0 4px;" id="identityPickBtn" aria-label="Switch person">${avatar(me, 'lg')}</button>
      </div>
    </div>
    ${renderQueueBanner()}
    <div class="container">
      <div class="hero">
        <div class="hero-eyebrow">Viewing as ${esc(me)}</div>
        <h1 style="margin:4px 0 0; font-size:28px; font-weight:600;">Your trips</h1>
      </div>
      ${state.trips.length === 0 ? `
        <div class="empty">
          <div class="empty-icon">${icon('flights')}</div>
          <h3>No trips yet</h3>
          <p>Create your first trip to start splitting costs and planning days.</p>
        </div>` : state.trips.map((t) => {
          const ws = viewWs(t.tripId);
          const roster = (ws?.roster || PRESET_CORE).filter((p) => p.active !== false);
          const bals = ws ? computeBalances(ws.roster, ws.expenses) : [];
          const myRow = bals.find((b) => b.person.displayName.toLowerCase() === me.toLowerCase());
          const myBal = myRow?.netBalance || 0;
          const showBal = Math.abs(myBal) > 0.01;
          const balLabel = myBal > 0 ? 'You are owed' : 'You owe';
          const balCls = myBal > 0 ? 'is-owed' : 'is-owes';
          return `
            <div class="card trip-card" data-trip="${esc(t.tripId)}">
              <div class="trip-banner ${t.coverPhotoUrl ? '' : 'no-photo'}">
                ${t.coverPhotoUrl ? `<img src="${esc(t.coverPhotoUrl)}" alt="${esc(t.tripName)}" />` : ''}
                <div class="trip-scrim">
                  <div class="trip-title">${esc(t.tripName)}</div>
                  <div class="trip-meta">${esc([t.destination, [t.startDate, t.endDate].filter(Boolean).map(formatLongDateFull).join(' to ')].filter(Boolean).join(' · '))}</div>
                </div>
              </div>
              <div class="trip-body">
                <div style="display:flex; justify-content:space-between; align-items:flex-end; gap:12px; min-height:40px;">
                  <div>
                    ${showBal ? `<div class="trip-balance-label ${balCls}">${balLabel}</div>
                    <div class="trip-balance-num ${balCls}">${formatMoney(Math.abs(myBal), t.baseCurrency)}</div>` : ''}
                  </div>
                  ${avatarStack(roster.map((p) => p.displayName))}
                </div>
              </div>
            </div>`;
        }).join('')}
    </div>
    <button class="fab fab-hub" id="createTripBtn">${icon('plus')}New trip</button>`;
}

function bindTripHub() {
  bindQueueBanner();
  document.getElementById('dismissInstallBtn')?.addEventListener('click', () => { state.dismissedInstallBanner = true; saveStored(); render(); });
  document.getElementById('syncBtn')?.addEventListener('click', async () => {
    if (Date.now() >= state.session.expiresAt) {
      try { await signInWithGoogle(''); } catch (e) { showToast(e.message); return; }
    }
    refreshAllTrips();
  });
  document.getElementById('identityPickBtn')?.addEventListener('click', openIdentityModal);
  document.getElementById('globalSettingsBtn')?.addEventListener('click', openGlobalSettingsModal);
  document.getElementById('createTripBtn')?.addEventListener('click', openCreateTripModal);
  document.querySelectorAll('.trip-card').forEach((el) => {
    el.addEventListener('click', () => {
      state.activeTripId = el.dataset.trip;
      state.activeTab = 'expenses';
      state.selectedAgendaDate = null;
      render();
    });
  });
}

function renderWorkspace(ws) {
  const navItems = [['expenses', 'Expenses', 'receipt'], ['agenda', 'Agenda', 'calendar'], ['photos', 'Photos', 'photo'], ['settings', 'Trip', 'tune']];
  return `
    <div class="trip-header">
      <button class="back-btn" id="backHubBtn" aria-label="Back to trips">${icon('back')}</button>
      <div class="th-text">
        <div class="th-title">${esc(ws.summary.tripName)}</div>
        <div class="th-sub">${esc(ws.summary.destination)}</div>
      </div>
      ${renderSyncPill()}
    </div>
    ${renderQueueBanner()}
    <div class="container">
      ${state.activeTab === 'expenses' ? renderExpensesTab(ws) : ''}
      ${state.activeTab === 'agenda' ? renderAgendaTab(ws) : ''}
      ${state.activeTab === 'photos' ? renderPhotosTab(ws) : ''}
      ${state.activeTab === 'settings' ? renderSettingsTab(ws) : ''}
    </div>
    <div class="bottom-nav">
      ${navItems.map(([k, label, ic]) => `<button class="nav-item ${state.activeTab === k ? 'active' : ''}" data-tab="${k}"><span class="nav-ico">${icon(ic)}</span><span>${label}</span></button>`).join('')}
    </div>`;
}

function bindWorkspace(ws) {
  bindQueueBanner();
  document.getElementById('backHubBtn')?.addEventListener('click', () => { state.activeTripId = null; render(); });
  document.getElementById('syncBtn')?.addEventListener('click', async () => {
    if (Date.now() >= state.session.expiresAt) {
      try { await signInWithGoogle(''); } catch (e) { showToast(e.message); return; }
    }
    refreshAllTrips();
  });
  document.querySelectorAll('.nav-item').forEach((btn) => {
    btn.addEventListener('click', () => { state.activeTab = btn.dataset.tab; render(); });
  });
  if (state.activeTab === 'expenses') bindExpensesTab(ws);
  if (state.activeTab === 'agenda') bindAgendaTab(ws);
  if (state.activeTab === 'photos') bindPhotosTab(ws);
  if (state.activeTab === 'settings') bindSettingsTab(ws);
}

// --- Tab A: Expenses ---
// "Nodes" are the people shown in Settle up and Balances: individuals, or couples when Combine couples is on.
function expenseNodes(ws) {
  const bals = computeBalances(ws.roster, ws.expenses);
  if (!state.coupleView) {
    return bals.map((b) => ({ label: b.person.displayName, ids: [b.person.personId], net: b.netBalance, primaryId: b.person.personId }))
      .filter((n) => Math.abs(n.net) >= 0.005 || ws.roster.find((r) => r.personId === n.primaryId)?.active !== false);
  }
  const couples = computeCoupleBalances(ws.roster, bals);
  return couples.map((c) => {
    const ids = bals.filter((b) => {
      const link = effectiveLink(b.person);
      const target = link ? ws.roster.find((r) => r.personId === link || r.displayName === link) : null;
      const key = target && target.personId !== b.person.personId ? target.personId : b.person.personId;
      return key === c.coupleKey;
    }).map((b) => b.person.personId);
    return { label: c.displayLabel, ids, net: c.netBalance, primaryId: c.primaryPersonId };
  }).filter((n) => Math.abs(n.net) >= 0.005 || n.ids.some((id) => ws.roster.find((r) => r.personId === id)?.active !== false));
}

function renderExpensesTab(ws) {
  const nodes = expenseNodes(ws);
  const transfers = pairTransfers(ws, nodes);
  if (state.expView === 'all') state.expView = 'settle';
  const view = state.expView;
  const money = (n) => formatMoney(n, ws.baseCurrency);
  const bals = computeBalances(ws.roster, ws.expenses);
  const pendingIds = new Set(state.pendingOps.filter((o) => o.tripId === ws.summary.tripId).map((o) => o.entryId));

  const payments = ws.expenses.filter((e) => e.type === 'PAYMENT')
    .sort((a, b) => (b.date || '').localeCompare(a.date || '') || (b.sheetRowNumber ?? 1e9) - (a.sheetRowNumber ?? 1e9));
  const sorted = ws.expenses.filter((e) => e.type === 'EXPENSE')
    .sort((a, b) => (b.date || '').localeCompare(a.date || '') || (b.sheetRowNumber ?? 1e9) - (a.sheetRowNumber ?? 1e9));
  const grouped = {};
  sorted.forEach((e) => { (grouped[e.date] ||= []).push(e); });

  const me = state.selectedIdentity.toLowerCase();
  const myRow = bals.find((b) => b.person.displayName.toLowerCase() === me);
  const myBal = myRow?.netBalance || 0;
  const groupSpend = sorted.reduce((s, e) => s + e.baseAmount, 0);
  const heroLine = myBal > 0.01 ? 'You are owed' : myBal < -0.01 ? 'You owe' : "You're all settled up";
    const paymentsReceived = myRow?.paymentsReceived || 0;
  const receivedNote = paymentsReceived > 0.005 ? `<div class="hero-recv">After ${money(paymentsReceived)} in payments received.</div>` : '';
  const heroLine = myBal > 0.01 ? 'You are owed' : myBal < -0.01 ? 'You owe' : "You're all settled up";
  const heroCls = myBal > 0.01 ? 'is-owed' : myBal < -0.01 ? 'is-owes' : '';
  const hero = `
    <div class="hero">
      <div class="hero-eyebrow">Your balance</div>
      <div class="hero-line ${heroCls}">${heroLine}</div>
      ${Math.abs(myBal) > 0.01 ? `<div class="hero-num ${heroCls}">${money(Math.abs(myBal))}</div>` : ''}
      ${receivedNote}
      <div class="hero-sub">
        <span><em>Group spend</em><strong>${money(groupSpend)}</strong><small>Whole trip</small></span>
        <span><em>You paid</em><strong>${money(myRow?.expensePaid || 0)}</strong></span>
        <span><em>Your share</em><strong>${money(myRow?.expenseShare || 0)}</strong></span>
      </div>
    </div>`;
  const settleBlock = view !== 'settle' ? '' : `
    <div class="section-label">Who pays whom</div>
    <div class="section-sub">What each person owes another directly. Anything they owe each other is netted into one amount.</div>
    <div class="list">
      ${ws.expenses.length === 0 ? `<p class="section-sub" style="margin:8px 0;">Nothing to settle yet. Add an expense to get started.</p>` : transfers.length === 0 ? `<p class="all-settled">Everyone is all settled up!</p>` : transfers.map((t, idx) => `
        <div class="row tappable pair-row" data-first="${esc(t.toPersonId)}" data-second="${esc(t.fromPersonId)}">
          ${avatar(t.fromName)}
          <div class="row-main">
            <div class="row-title">${esc(t.fromName)}</div>
            <div class="row-sub lg">pays ${esc(t.toName)}</div>
          </div>
          <div class="row-end">
            <div class="row-amt">${money(t.amount)}</div>
            <button class="btn-text record-pay-btn" data-idx="${idx}">Record payment</button>
          </div>
        </div>`).join('')}
    </div>`;

  const balBlock = view !== 'balances' ? '' : `
    <div class="section-label">Balances</div>
    <div class="section-sub">Tap someone to see who owes them and who they owe.</div>
    <div class="list">
      ${nodes.map((n, i) => {
        const net = n.net;
        const cls = net > 0.01 ? 'is-owed' : net < -0.01 ? 'is-owes' : '';
        const txt = net > 0.01 ? 'gets back' : net < -0.01 ? 'owes' : 'settled up';
        return `<div class="row tappable node-row" data-node="${i}">
          ${avatar(n.label)}
          <div class="row-main">
            <div class="row-title">${esc(n.label)}</div>
          </div>
          <div class="row-end"><div class="row-amt ${cls}">${money(Math.abs(net) > 0.01 ? Math.abs(net) : 0)}</div><div class="row-sub">${txt}</div></div>
        </div>`;
      }).join('')}
    </div>`;

  const entryRow = (e) => {
    const bens = Object.entries(e.allocationsByPersonId).filter(([, v]) => v > 0).map(([pid]) => ws.roster.find((p) => p.personId === pid)?.displayName).filter(Boolean);
    const adHoc = ['EXACT_AMOUNTS', 'SHARES', 'PERCENTAGES'].includes(e.splitMode);
    const isPay = e.type === 'PAYMENT';
    const waitingTag = pendingIds.has(e.entryId) ? ' <span class="pill pill-amber" style="font-size:11px; padding:2px 8px;">Waiting to sync</span>' : '';
    const sub = isPay
      ? `${esc(e.paidByName)} paid ${esc(bens.join(', '))}`
      : `${esc(e.paidByName)} paid &middot; split ${bens.length === ws.roster.length ? 'with everyone' : plural(bens.length, 'way', 'ways')}`;
    return `<div class="row tappable exp-row" data-entry="${esc(e.entryId)}">
      <span class="cat-icon ${isPay ? 'pay' : ''}">${icon(isPay ? 'payment' : categoryIconName(e.category))}</span>
      <div class="row-main">
        <div class="row-title">${esc(e.title)}${waitingTag} ${adHoc ? `<span class="pill pill-amber" style="font-size:11px; padding:2px 8px;">Custom split</span>` : ''}</div>
        <div class="row-sub">${sub}</div>
        ${e.notes ? `<div class="row-sub" style="color:var(--cobalt);">${esc(e.notes)}</div>` : ''}
      </div>
      <div class="row-end">
        <div class="row-amt">${money(e.baseAmount)}</div>
        ${e.currency !== ws.baseCurrency ? `<div class="row-sub">${formatMoney(e.originalAmount, e.currency)}</div>` : ''}
      </div>
    </div>`;
  };

  const logBlock = view !== 'expenses' ? '' : Object.keys(grouped).length === 0 ? `
    <div class="empty-card">
      <strong>No expenses logged yet</strong>
      <span>Tap Add expense below to split a bill or record a payment.</span>
    </div>` : Object.entries(grouped).map(([date, list]) => `
      <div class="date-head">${esc(formatFullDate(date))}</div>
      <div class="list">${list.map(entryRow).join('')}</div>`).join('');

  const payGrouped = {};
  payments.forEach((e) => { (payGrouped[e.date] ||= []).push(e); });
  const payBlock = view !== 'payments' ? '' : payments.length === 0 ? `
    <div class="empty-card">
      <strong>No payments yet</strong>
      <span>When someone pays someone back, record it under Settle up and it will show here.</span>
    </div>` : Object.entries(payGrouped).map(([date, list]) => `
      <div class="date-head">${esc(formatFullDate(date))}</div>
      <div class="list">${list.map(entryRow).join('')}</div>`).join('');

  return `
    ${hero}
    <div class="seg seg4" id="expViewSeg">
      ${[['settle', 'Settle up'], ['balances', 'Balances'], ['expenses', 'Expenses'], ['payments', 'Payments']].map(([k, l]) => `<button data-view="${k}" class="${view === k ? 'active' : ''}">${l}</button>`).join('')}
    </div>
    ${view === 'settle' || view === 'balances' ? `<label class="couple-row"><span>Combine couples</span><input type="checkbox" class="switch" role="switch" id="coupleToggle" ${state.coupleView ? 'checked' : ''} /></label>` : ''}
    ${settleBlock}
    ${balBlock}
    ${logBlock}
    ${payBlock}
    <button class="fab" id="addExpenseBtn">${icon('plus')}${view === 'payments' ? 'Add payment' : 'Add expense'}</button>`;
}

function bindExpensesTab(ws) {
  document.getElementById('coupleToggle')?.addEventListener('change', () => { state.coupleView = !state.coupleView; render(); });
  document.querySelectorAll('#expViewSeg button').forEach((b) => b.addEventListener('click', () => { state.expView = b.dataset.view; render(); }));
  document.getElementById('addExpenseBtn')?.addEventListener('click', () => openExpenseModal(ws, null, null, state.expView === 'payments' ? 'PAYMENT' : 'EXPENSE'));
  document.querySelectorAll('.exp-row').forEach((el) => {
    el.addEventListener('click', () => {
      const entry = ws.expenses.find((x) => x.entryId === el.dataset.entry);
      if (entry) openExpenseModal(ws, entry, null);
    });
  });
  const nodes = expenseNodes(ws);
  const transfers = pairTransfers(ws, nodes);
  document.querySelectorAll('.record-pay-btn').forEach((btn) => {
    btn.addEventListener('click', (ev) => { ev.stopPropagation(); openExpenseModal(ws, null, transfers[Number(btn.dataset.idx)]); });
  });
  const nodeByPrimary = (id) => nodes.find((n) => n.primaryId === id || n.ids.includes(id));
  document.querySelectorAll('.pair-row').forEach((el) => {
    el.addEventListener('click', () => {
      const first = nodeByPrimary(el.dataset.first), second = nodeByPrimary(el.dataset.second);
      if (first && second) openLedgerDetail(ws, nodes, [{ kind: 'pair', first, second }]);
    });
  });
  document.querySelectorAll('.node-row').forEach((el) => {
    el.addEventListener('click', () => openLedgerDetail(ws, nodes, [{ kind: 'person', node: nodes[Number(el.dataset.node)] }]));
  });
}

// Person / pair detail sheet. `stack` lets the person drill from a person into a pair and go back.
function openLedgerDetail(ws, nodes, stack) {
  const top = stack[stack.length - 1];
  const money = (n) => formatMoney(n, ws.baseCurrency);
  let body = '';
  let title = '';
  if (top.kind === 'person') {
    const node = top.node;
    const net = node.net;
    const others = nodes.filter((n) => n !== node).map((o) => ({ node: o, owedToMe: pairSummary(ws.roster, ws.expenses, node.ids, o.ids).netOwedToFirst }));
    const owesMe = others.filter((o) => o.owedToMe > 0.005);
    const iOwe = others.filter((o) => o.owedToMe < -0.005);
    title = node.label;
    const headCls = net > 0.01 ? 'is-owed' : net < -0.01 ? 'is-owes' : '';
    const head = net > 0.01 ? `is owed ${money(net)} overall` : net < -0.01 ? `owes ${money(-net)} overall` : 'is all settled up';
    const section = (label, list, sign) => list.length === 0 ? '' : `
      <div class="section-label">${label}</div>
      <div class="list">${list.map((o) => {
        const idx = nodes.indexOf(o.node);
        return `<div class="row tappable ld-open" data-other="${idx}">
          ${avatar(o.node.label)}
          <div class="row-main"><div class="row-title">${esc(o.node.label)}</div></div>
          <div class="row-end"><div class="row-amt ${sign > 0 ? 'is-owed' : 'is-owes'}">${money(Math.abs(o.owedToMe))}</div></div>
        </div>`;
      }).join('')}</div>`;
    body = `
      <div class="ld-head ${headCls}">${esc(node.label)} ${head}</div>
      ${section(`Who owes ${esc(node.label)}`, owesMe, 1)}
      ${section(`Who ${esc(node.label)} owes`, iOwe, -1)}
      ${owesMe.length === 0 && iOwe.length === 0 ? '<p class="muted">Nothing outstanding with anyone.</p>' : ''}
      <p class="hint">Tap a person to see the expenses and payments between you two.</p>`;
  } else {
    const { first, second } = top;
    const sum = pairSummary(ws.roster, ws.expenses, first.ids, second.ids);
    title = `${first.label} & ${second.label}`;
    const net = sum.netOwedToFirst;
    const head = net > 0.005 ? `${second.label} owes ${first.label} ${money(net)}` : net < -0.005 ? `${first.label} owes ${second.label} ${money(-net)}` : `${first.label} and ${second.label} are settled up`;
    body = `
      <div class="ld-head ${net > 0.005 ? 'is-owed' : net < -0.005 ? 'is-owes' : ''}">${esc(head)}</div>
      ${sum.lines.length === 0 ? `<p class="muted">No expenses or payments directly between them.</p>` : `
      <div class="list">${sum.lines.map((l) => {
        const e = l.entry;
        const isPay = e.type === 'PAYMENT';
        const cls = l.amountOwedToFirst > 0 ? 'is-owed' : 'is-owes';
        const who = l.amountOwedToFirst > 0 ? `${second.label} owes ${first.label}` : `${first.label} owes ${second.label}`;
        return `<div class="row tappable ld-entry" data-entry="${esc(e.entryId)}">
          <span class="cat-icon ${isPay ? 'pay' : ''}">${icon(isPay ? 'payment' : categoryIconName(e.category))}</span>
          <div class="row-main"><div class="row-title">${esc(e.title)}${isPay ? ' <span class="pill pill-ice" style="font-size:11px; padding:2px 8px;">Payment</span>' : ''}</div>
            <div class="row-sub">${esc(formatLongDate(e.date))} &middot; ${esc(who)}</div></div>
          <div class="row-end"><div class="row-amt ${cls}">${money(Math.abs(l.amountOwedToFirst))}</div></div>
        </div>`;
      }).join('')}</div>`}`;
  }
  showModal(`
    <div style="display:flex; align-items:center; gap:8px; margin-bottom:8px;">
      ${stack.length > 1 ? `<button class="icon-btn" id="ldBack" aria-label="Back">${icon('back')}</button>` : ''}
      <h3 style="margin:0; flex:1;">${esc(title)}</h3>
      <button class="btn-text" id="ldClose">Close</button>
    </div>
    ${body}`, () => {
    document.getElementById('ldClose').addEventListener('click', closeModal);
    document.getElementById('ldBack')?.addEventListener('click', () => openLedgerDetail(ws, nodes, stack.slice(0, -1)));
    document.querySelectorAll('.ld-open').forEach((el) => el.addEventListener('click', () => {
      openLedgerDetail(ws, nodes, [...stack, { kind: 'pair', first: top.node, second: nodes[Number(el.dataset.other)] }]);
    }));
    document.querySelectorAll('.ld-entry').forEach((el) => el.addEventListener('click', () => {
      const entry = ws.expenses.find((x) => x.entryId === el.dataset.entry);
      if (entry) openExpenseModal(ws, entry, null);
    }));
  });
}

// --- Tab B: Agenda ---
function renderAgendaTab(ws) {
  const days = ws.agendaDays.length ? ws.agendaDays : enumerateDays(ws.summary.startDate, ws.summary.endDate).map((d, i) => ({
    date: d, dayNumber: i + 1, location: '', activities: '', accommodations: '', notes: '', coverImageUrl: ''
  }));
  const auto = selectAutoDate(ws.summary.startDate, ws.summary.endDate);
  if (!state.selectedAgendaDate || !days.some((d) => d.date === state.selectedAgendaDate)) {
    state.selectedAgendaDate = auto.date || days[0]?.date;
  }
  const day = days.find((d) => d.date === state.selectedAgendaDate) || days[0];

  return `
    <div class="seg">
      <button id="agendaDailyBtn" class="${state.agendaMode === 'daily' ? 'active' : ''}">Daily View</button>
      <button id="agendaOverviewBtn" class="${state.agendaMode === 'overview' ? 'active' : ''}">Quick Overview</button>
    </div>
    ${state.agendaMode === 'overview' ? days.map((d) => `
      <div class="card overview-day" data-date="${esc(d.date)}" style="display:flex; gap:10px; align-items:center; cursor:pointer;">
        <div style="width:64px; height:64px; border-radius:10px; overflow:hidden; background:var(--ice); flex-shrink:0; display:flex; align-items:center; justify-content:center; font-weight:700; color:var(--cobalt);">
          ${d.coverImageUrl ? `<img src="${esc(d.coverImageUrl)}" style="width:100%; height:100%; object-fit:cover;" />` : `D${d.dayNumber}`}
        </div>
        <div class="overview-text">
          <strong>Day ${d.dayNumber} &middot; ${formatShortDate(d.date)}${formatLocations(d.location) ? ` &mdash; ${esc(formatLocations(d.location))}` : ''}</strong>
        </div>
      </div>`).join('') : day ? `
      <div class="date-strip">
        ${days.map((d) => `<button class="chip day-pill ${d.date === day.date ? 'active' : 'outline'}" data-date="${esc(d.date)}">Day ${d.dayNumber} &middot; ${esc(formatShortDate(d.date))}</button>`).join('')}
      </div>
      <div class="card trip-card agenda-hero" style="margin-bottom:12px;">
        <div class="trip-banner" style="height:180px;">
          ${day.coverImageUrl ? `<img src="${esc(day.coverImageUrl)}" alt="" />` : ''}
          <div class="trip-scrim">
            ${formatLocations(day.location)
              ? `<div style="font-size:12px; opacity:0.9;">Day ${day.dayNumber} &middot; ${esc(formatLongDate(day.date))}</div><div class="trip-title">${esc(formatLocations(day.location))}</div>`
              : `<div style="font-size:12px; opacity:0.9;">Day ${day.dayNumber}</div><div class="trip-title">${esc(formatFullDate(day.date))}</div>`}
          </div>
          <button id="changeDayImgBtn" class="btn-outline btn-sm" style="position:absolute; top:10px; right:10px; background:rgba(255,255,255,0.92);">
            ${day.coverImageUrl ? 'Change Cover Image' : 'Add Cover Image'}
          </button>
        </div>
      </div>
      <div class="card">
        <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:6px;">
          <h3 class="plan-title">Plan for the day</h3>
          <button id="editDayBtn" class="btn-text edit-day">${icon('edit')}Edit Day</button>
        </div>
        ${(() => {
          const sections = [['Location', formatLocations(day.location)], ['Activities', day.activities], ['Accommodations', day.accommodations], ['Notes', day.notes]].filter((x) => x[1]);
          return sections.length
            ? sections.map(([label, value]) => `<div style="margin-top:12px;"><strong style="font-size:12px; color:var(--muted);">${label}</strong><div style="font-size:14px; white-space:pre-wrap; overflow-wrap:anywhere;">${linkifyHtml(value)}</div></div>`).join('')
            : `<div class="muted" style="font-size:14px;">Nothing planned for this day yet.</div>`;
        })()}
      </div>` : ''}`;
}

function bindAgendaTab(ws) {
  document.getElementById('agendaDailyBtn')?.addEventListener('click', () => { state.agendaMode = 'daily'; render(); });
  document.getElementById('agendaOverviewBtn')?.addEventListener('click', () => { state.agendaMode = 'overview'; render(); });
  document.querySelectorAll('.overview-day').forEach((el) => {
    el.addEventListener('click', () => { state.selectedAgendaDate = el.dataset.date; state.agendaMode = 'daily'; render(); });
  });
  document.querySelectorAll('.day-pill').forEach((el) => {
    el.addEventListener('click', () => { state.selectedAgendaDate = el.dataset.date; render(); });
  });
  const days = ws.agendaDays.length ? ws.agendaDays : enumerateDays(ws.summary.startDate, ws.summary.endDate).map((d, i) => ({
    date: d, dayNumber: i + 1, location: '', activities: '', accommodations: '', notes: '', coverImageUrl: ''
  }));
  const day = days.find((d) => d.date === state.selectedAgendaDate) || days[0];
  document.getElementById('changeDayImgBtn')?.addEventListener('click', () => openImageModal(ws, `Day ${day.dayNumber} Cover Image`, day.coverImageUrl, '', async (url) => {
    await saveAgendaDay(ws, { ...day, coverImageUrl: url });
  }));
  document.getElementById('editDayBtn')?.addEventListener('click', () => openEditDayModal(ws, day));
}

// --- Tab C: Photos ---
// A Google-Photos-style album: newest day first, square tiles, tap to open, swipe between photos.
// Optional narrowing of the gallery by who added a photo and by day. Empty means "show everything", which is the default.
function photoUploader(p) { return String(p.uploadedBy || '').trim() || 'Unknown'; }
function photoFilterFor(ws) {
  const f = state.photoFilter && state.photoFilter.tripId === state.activeTripId ? state.photoFilter : null;
  const ups = new Set(ws.photos.map(photoUploader));
  const days = new Set(ws.photos.map((p) => p.dayDate || ''));
  // Choices that no longer exist (for example after deleting someone's only photo) are dropped.
  return {
    tripId: state.activeTripId,
    uploaders: new Set([...(f ? f.uploaders : [])].filter((u) => ups.has(u))),
    days: new Set([...(f ? f.days : [])].filter((d) => days.has(d)))
  };
}
function photoFilterCount(f) { return (f.uploaders.size ? 1 : 0) + (f.days.size ? 1 : 0); }
function applyPhotoFilter(ws, list) {
  const f = photoFilterFor(ws);
  return list.filter((p) => (!f.uploaders.size || f.uploaders.has(photoUploader(p))) && (!f.days.size || f.days.has(p.dayDate || '')));
}
function photoFilterOptions(ws) {
  const uploaders = [...new Set(ws.photos.map(photoUploader))].sort((a, b) => a.toLowerCase().localeCompare(b.toLowerCase()));
  const all = [...new Set(ws.photos.map((p) => p.dayDate || ''))];
  const days = all.filter(Boolean).sort().reverse().concat(all.filter((d) => !d));
  return { uploaders, days };
}
function photoFilterHasChoices(ws) { const o = photoFilterOptions(ws); return o.uploaders.length > 1 || o.days.length > 1; }
function setPhotoFilter(f) { state.photoFilter = f; state.photoSel = null; }
function openPhotoFilterModal() {
  const ws = viewWs(state.activeTripId);
  const f = photoFilterFor(ws);
  const o = photoFilterOptions(ws);
  const shown = applyPhotoFilter(ws, ws.photos).length;
  const chips = (items, group, active, label) => `<div class="chips-wrap">${items.map((v) => `<button class="chip ${active.has(v) ? 'active' : 'outline'} pf-chip" data-group="${group}" data-v="${esc(v)}" aria-pressed="${active.has(v)}">${active.has(v) ? '&#10003; ' : ''}${esc(label(v))}</button>`).join('')}</div>`;
  showModal(`
    <h3>Filter photos</h3>
    ${o.uploaders.length > 1 ? `<div class="field"><label>Added by</label>${chips(o.uploaders, 'up', f.uploaders, (v) => v)}</div>` : ''}
    ${o.days.length > 1 ? `<div class="field"><label>Day</label>${chips(o.days, 'day', f.days, (v) => (v ? formatLongDate(v) : 'Undated'))}</div>` : ''}
    <div class="row-2">
      <button class="btn-outline" id="pfClear" ${photoFilterCount(f) ? '' : 'disabled'}>Clear</button>
      <button class="btn-primary" id="pfDone">${shown === 1 ? 'Show 1 photo' : `Show ${shown} photos`}</button>
    </div>`, () => {
    document.querySelectorAll('.pf-chip').forEach((b) => b.addEventListener('click', () => {
      const next = { tripId: f.tripId, uploaders: new Set(f.uploaders), days: new Set(f.days) };
      const set = b.dataset.group === 'up' ? next.uploaders : next.days;
      if (set.has(b.dataset.v)) set.delete(b.dataset.v); else set.add(b.dataset.v);
      setPhotoFilter(next); render(); openPhotoFilterModal();
    }));
    document.getElementById('pfClear').addEventListener('click', () => { setPhotoFilter({ tripId: f.tripId, uploaders: new Set(), days: new Set() }); render(); openPhotoFilterModal(); });
    document.getElementById('pfDone').addEventListener('click', closeModal);
  });
}

function sortedPhotos(ws) {
  return applyPhotoFilter(ws, [...ws.photos]).sort((a, b) => (b.dayDate || '').localeCompare(a.dayDate || '') || String(b.uploadedAt || '').localeCompare(String(a.uploadedAt || '')));
}

function renderPhotosTab(ws) {
  const photos = sortedPhotos(ws);
  const groups = [];
  photos.forEach((p) => {
    const last = groups[groups.length - 1];
    if (last && last.date === p.dayDate) last.items.push(p); else groups.push({ date: p.dayDate, items: [p] });
  });
  return `
    <div id="photoRoot" class="${state.photoSel ? 'selecting' : ''}">
    ${ws.photos.length === 0 ? `<div class="empty"><div class="empty-icon">${icon('photo')}</div><h3>No photos yet</h3><p>Add photos to share them with the group.</p></div>` : `
      <div class="photo-toolbar"><span class="muted" style="font-size:13px;">Touch and hold a photo to select</span><span class="photo-tools">${photoFilterHasChoices(ws) ? `<button class="btn-text pf-btn" id="photoFilterBtn">${icon('filter')}<span>${photoFilterCount(photoFilterFor(ws)) ? `Filter &middot; ${photoFilterCount(photoFilterFor(ws))}` : 'Filter'}</span></button>` : ''}<button class="btn-text" id="photoSelectBtn">Select</button></span></div>
      ${photos.length === 0 ? `<div class="empty"><h3>No photos match this filter</h3><button class="btn-outline" id="photoClearFilter">Clear filter</button></div>` : ''}
      ${groups.map((g) => `
      <div class="date-head photo-day"><span>${esc(g.date ? formatFullDate(g.date) : 'Undated')}</span><button class="btn-text sel-day" data-date="${esc(g.date)}">Select day</button></div>
      <div class="photo-grid">
        ${g.items.map((p) => `<div class="photo-tile" data-pid="${esc(p.photoId)}"><img src="${esc(p.imageUrl)}" alt="Trip photo" loading="lazy" draggable="false" /><span class="sel-badge">${icon('checkcircle')}</span></div>`).join('')}
      </div>`).join('')}`}
    <div class="photo-selbar" id="photoSelBar">
      <button class="btn-text" id="selCancel">Cancel</button>
      <span id="selCount" class="sel-count"></span>
      <button class="sel-act" id="selShare" aria-label="Share">${icon('share')}<span>Share</span></button>
      <button class="sel-act" id="selSave" aria-label="Save to phone">${icon('download')}<span>Save</span></button>
      <button class="sel-act" id="selDay" aria-label="Change day">${icon('calendar')}<span>Day</span></button>
      <button class="sel-act sel-danger" id="selDelete" aria-label="Delete">${icon('trash')}<span>Delete</span></button>
    </div>
    <input type="file" id="photoFileInput" accept="image/jpeg,image/png,image/webp,image/heic,image/heif" class="hidden" />
    <button class="fab fab-icon" id="addPhotoBtn" aria-label="Add photo">${icon('addphoto')}</button>
    </div>`;
}

function bindPhotosTab(ws) {
  const input = document.getElementById('photoFileInput');
  document.getElementById('addPhotoBtn')?.addEventListener('click', () => input.click());
  input?.addEventListener('change', (ev) => {
    const file = ev.target.files?.[0];
    input.value = '';
    if (!file) return;
    const mime = (file.type || '').toLowerCase();
    const ext = (file.name.split('.').pop() || '').toLowerCase();
    if (mime.startsWith('video/') || VIDEO_EXTS.has(ext) || (mime && !ALLOWED_MIMES.has(mime))) {
      showToast('Only photos are allowed in QMAT Trips.');
      return;
    }
    uploadTripPhoto(ws, file);
  });
  const ordered = sortedPhotos(ws);
  const byId = new Map(ordered.map((p) => [p.photoId, p]));
  const root = document.getElementById('photoRoot');
  const tiles = [...document.querySelectorAll('.photo-tile')];
  // Selection lives in state.photoSel (a Set of photo ids) and is drawn straight onto the page, with no re-render.
  const paint = () => {
    const sel = state.photoSel;
    root.classList.toggle('selecting', !!sel);
    tiles.forEach((el) => el.classList.toggle('picked', !!sel && sel.has(el.dataset.pid)));
    const n = sel ? sel.size : 0;
    const c = document.getElementById('selCount');
    if (c) c.textContent = n ? `${n} selected` : 'Select photos';
    ['selShare', 'selSave', 'selDay', 'selDelete'].forEach((id) => { const b = document.getElementById(id); if (b) b.disabled = n === 0; });
  };
  const toggle = (pid) => {
    if (!state.photoSel) state.photoSel = new Set();
    if (state.photoSel.has(pid)) state.photoSel.delete(pid); else state.photoSel.add(pid);
    paint();
  };
  const picked = () => [...(state.photoSel || [])].map((id) => byId.get(id)).filter(Boolean);
  const leave = () => { state.photoSel = null; paint(); };

  document.getElementById('photoSelectBtn')?.addEventListener('click', () => { state.photoSel = new Set(); paint(); });
  document.getElementById('photoFilterBtn')?.addEventListener('click', openPhotoFilterModal);
  document.getElementById('photoClearFilter')?.addEventListener('click', () => { setPhotoFilter({ tripId: state.activeTripId, uploaders: new Set(), days: new Set() }); render(); });
  document.getElementById('selCancel')?.addEventListener('click', leave);
  document.querySelectorAll('.sel-day').forEach((btn) => btn.addEventListener('click', () => {
    if (!state.photoSel) state.photoSel = new Set();
    const ids = ordered.filter((p) => (p.dayDate || '') === btn.dataset.date).map((p) => p.photoId);
    const all = ids.every((id) => state.photoSel.has(id));
    ids.forEach((id) => (all ? state.photoSel.delete(id) : state.photoSel.add(id)));
    paint();
  }));

  let holdTimer = null, held = false, startX = 0, startY = 0;
  const cancelHold = () => { clearTimeout(holdTimer); holdTimer = null; };
  tiles.forEach((el) => {
    el.addEventListener('contextmenu', (e) => e.preventDefault());
    el.addEventListener('pointerdown', (e) => {
      held = false; startX = e.clientX; startY = e.clientY;
      cancelHold();
      holdTimer = setTimeout(() => {
        held = true;
        if (navigator.vibrate) { try { navigator.vibrate(15); } catch (_) {} }
        if (!state.photoSel) state.photoSel = new Set();
        state.photoSel.add(el.dataset.pid);
        paint();
      }, 450);
    });
    el.addEventListener('pointermove', (e) => { if (Math.abs(e.clientX - startX) > 8 || Math.abs(e.clientY - startY) > 8) cancelHold(); });
    ['pointerup', 'pointercancel', 'pointerleave'].forEach((t) => el.addEventListener(t, cancelHold));
    el.addEventListener('click', () => {
      if (held) { held = false; return; }
      if (state.photoSel) { toggle(el.dataset.pid); return; }
      const idx = ordered.findIndex((x) => x.photoId === el.dataset.pid);
      if (idx >= 0) openPhotoViewerModal(ordered, idx, { onDelete: (p) => deletePhotos(ws, [p]), onShare: (p) => sharePhotos([p]) });
    });
  });

  document.getElementById('selShare')?.addEventListener('click', () => { const list = picked(); leave(); if (list.length) sharePhotos(list); });
  document.getElementById('selSave')?.addEventListener('click', () => { const list = picked(); leave(); if (list.length) savePhotosToDevice(list); });
  document.getElementById('selDelete')?.addEventListener('click', () => {
    const list = picked(); if (!list.length) return;
    const n = list.length;
    showModal(`
      <h3>${n === 1 ? 'Delete this photo?' : `Delete ${n} photos?`}</h3>
      <p class="muted" style="margin:0 0 14px;">This removes ${n === 1 ? 'it' : 'them'} from the shared album for everyone on the trip.</p>
      <div class="row-2"><button class="btn-outline" id="delKeep">Keep</button><button class="btn-primary danger" id="delGo">Delete</button></div>`, () => {
      document.getElementById('delKeep').addEventListener('click', closeModal);
      document.getElementById('delGo').addEventListener('click', () => { closeModal(); state.photoSel = null; deletePhotos(ws, list); });
    });
  });
  document.getElementById('selDay')?.addEventListener('click', () => {
    const list = picked(); if (!list.length) return;
    const days = enumerateDays(ws.summary.startDate, ws.summary.endDate);
    showModal(`
      <h3>Move to which day?</h3>
      <div class="field"><select id="moveDaySel">${days.map((d) => `<option value="${esc(d)}">${esc(formatFullDate(d))}</option>`).join('')}</select></div>
      <div class="row-2"><button class="btn-outline" id="mvCancel">Cancel</button><button class="btn-primary" id="mvGo">Move</button></div>`, () => {
      document.getElementById('mvCancel').addEventListener('click', closeModal);
      document.getElementById('mvGo').addEventListener('click', () => {
        const day = document.getElementById('moveDaySel').value; closeModal(); state.photoSel = null; movePhotosToDay(ws, list, day);
      });
    });
  });
  paint();
}

// --- Photo helpers: date taken, delete, move day, save to phone ---
// Reads the camera date (EXIF DateTimeOriginal) out of the first part of a JPEG or HEIC file. Returns "YYYY-MM-DD" or null.
async function readPhotoTakenDate(file) {
  try {
    const buf = await file.slice(0, 524288).arrayBuffer();
    return exifDateFromBuffer(buf);
  } catch (_) { return null; }
}

function plausiblePhotoDay(y, mo, d) {
  const dt = new Date(y, mo - 1, d);
  if (dt.getFullYear() !== y || dt.getMonth() !== mo - 1 || dt.getDate() !== d) return null;
  if (y < 2001 || dt.getTime() > Date.now() + 86400000 * 1.5) return null;
  return `${String(y).padStart(4, '0')}-${String(mo).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
}

function exifDateFromBuffer(buf) {
  const b = new Uint8Array(buf);
  let at = -1;
  for (let i = 0; i < b.length - 12; i++) {
    if (b[i] === 0x45 && b[i + 1] === 0x78 && b[i + 2] === 0x69 && b[i + 3] === 0x66 && b[i + 4] === 0 && b[i + 5] === 0) { at = i + 6; break; }
  }
  if (at < 0) return null;
  const dv = new DataView(buf);
  const t = at;
  try {
    const le = dv.getUint16(t) === 0x4949;
    if (dv.getUint16(t + 2, le) !== 42) return null;
    const r16 = (o) => dv.getUint16(t + o, le);
    const r32 = (o) => dv.getUint32(t + o, le);
    const find = (ifd, tag) => {
      const n = r16(ifd);
      for (let i = 0; i < n && i < 400; i++) { const e = ifd + 2 + i * 12; if (r16(e) === tag) return e; }
      return -1;
    };
    const text = (e) => {
      const count = r32(e + 4);
      const off = count > 4 ? r32(e + 8) : e + 8;
      let out = '';
      for (let k = 0; k < count - 1 && k < 40; k++) out += String.fromCharCode(dv.getUint8(t + off + k));
      return out;
    };
    const ifd0 = r32(4);
    const candidates = [];
    const ptr = find(ifd0, 0x8769);
    if (ptr >= 0) {
      const exifIfd = r32(ptr + 8);
      [0x9003, 0x9004].forEach((tag) => { const e = find(exifIfd, tag); if (e >= 0) candidates.push(text(e)); });
    }
    const e0 = find(ifd0, 0x0132);
    if (e0 >= 0) candidates.push(text(e0));
    for (const c of candidates) {
      const m = /^(\d{4}):(\d{2}):(\d{2})/.exec(c.trim());
      if (m) { const day = plausiblePhotoDay(+m[1], +m[2], +m[3]); if (day) return day; }
    }
  } catch (_) { /* truncated or odd file: no date */ }
  return null;
}

// The day the photo was taken, from the camera date in the file. No date in the file means the photo stays undated:
// it is never guessed from the upload day or the file's modified time.
async function photoTakenDay(file) {
  return (await readPhotoTakenDate(file)) || '';
}

async function deletePhotos(ws, list) {
  if (!list.length) return;
  state.syncStatus = 'syncing'; render();
  try {
    if (!DEMO) {
      const tab = ws.summary.photosTabName;
      const sheetId = (await getSheetMap(state.spreadsheetId))[tab];
      if (sheetId == null) throw new Error('Photos tab not found.');
      const col = await getValues(state.spreadsheetId, `'${tab}'!A1:A1000`);
      const ids = new Set(list.map((p) => p.photoId));
      const rows = [];
      col.forEach((r, i) => { if (i >= 1 && ids.has(String((r && r[0]) || '').trim())) rows.push(i); });
      if (rows.length) {
        await apiFetch(`${SHEETS_BASE}/${state.spreadsheetId}:batchUpdate`, {
          method: 'POST', headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ requests: rows.sort((a, b) => b - a).map((i) => ({ deleteDimension: { range: { sheetId, dimension: 'ROWS', startIndex: i, endIndex: i + 1 } } })) })
        });
      }
      const token = await getValidToken();
      await Promise.all(list.filter((p) => p.driveFileId).map((p) => fetch(`${DRIVE_BASE}/${p.driveFileId}`, {
        method: 'PATCH', headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' }, body: JSON.stringify({ trashed: true })
      }).catch(() => {})));
    }
    const gone = new Set(list.map((p) => p.photoId));
    const cur = state.workspaces[ws.summary.tripId] || ws;
    state.workspaces[ws.summary.tripId] = { ...cur, photos: cur.photos.filter((p) => !gone.has(p.photoId)) };
    state.syncStatus = 'synced'; showToast(list.length === 1 ? 'Photo deleted' : `${list.length} photos deleted`);
  } catch (e) { state.syncStatus = 'error'; showToast(e.message); }
  render();
}

async function movePhotosToDay(ws, list, dayDate) {
  if (!list.length) return;
  state.syncStatus = 'syncing'; render();
  try {
    if (!DEMO) {
      const tab = ws.summary.photosTabName;
      const col = await getValues(state.spreadsheetId, `'${tab}'!A1:A1000`);
      const ids = new Set(list.map((p) => p.photoId));
      for (let i = 1; i < col.length; i++) {
        if (ids.has(String((col[i] && col[i][0]) || '').trim())) await updateValues(state.spreadsheetId, `'${tab}'!D${i + 1}`, [[dateCell(dayDate)]]);
      }
    }
    const moved = new Set(list.map((p) => p.photoId));
    const cur = state.workspaces[ws.summary.tripId] || ws;
    state.workspaces[ws.summary.tripId] = { ...cur, photos: cur.photos.map((p) => (moved.has(p.photoId) ? { ...p, dayDate } : p)) };
    state.syncStatus = 'synced'; showToast('Day changed');
  } catch (e) { state.syncStatus = 'error'; showToast(e.message); }
  render();
}

async function fetchPhotoBlob(p) {
  if (!DEMO && p.driveFileId) {
    try {
      const token = await getValidToken();
      const r = await fetch(`${DRIVE_BASE}/${p.driveFileId}?alt=media`, { headers: { Authorization: `Bearer ${token}` } });
      if (r.ok) return await r.blob();
    } catch (_) { /* try the public link next */ }
  }
  const r2 = await fetch(p.imageUrl);
  if (!r2.ok) throw new Error('Could not get one of the photos.');
  return r2.blob();
}

async function buildPhotoFiles(list) {
  const files = [];
  for (const p of list) {
    const blob = await fetchPhotoBlob(p);
    const type = blob.type && blob.type.startsWith('image/') ? blob.type : (p.mimeType || 'image/jpeg');
    const ext = type.includes('png') ? 'png' : type.includes('webp') ? 'webp' : type.includes('heic') ? 'heic' : 'jpg';
    files.push(new File([blob], `QMAT_${p.dayDate || 'photo'}_${p.photoId}.${ext}`, { type }));
  }
  return files;
}

// Gets the photos first, then asks for one tap on Save so the phone's share sheet is allowed to open.
async function savePhotosToDevice(list) {
  showToast(list.length === 1 ? 'Getting photo...' : `Getting ${list.length} photos...`);
  let files;
  try { files = await buildPhotoFiles(list); } catch (e) { showToast(e.message || 'Could not get the photos.'); return; }
  const canShare = !!(navigator.canShare && navigator.canShare({ files }));
  const n = files.length;
  showModal(`
    <h3>${n === 1 ? '1 photo is' : `${n} photos are`} ready</h3>
    <p class="muted" style="margin:0 0 14px;">${canShare ? 'Tap Save, then choose Save Image in the sheet that opens.' : 'Tap Save and your browser will download them.'}</p>
    <div class="row-2"><button class="btn-outline" id="dlCancel">Cancel</button><button class="btn-primary" id="dlGo">Save</button></div>`, () => {
    document.getElementById('dlCancel').addEventListener('click', closeModal);
    document.getElementById('dlGo').addEventListener('click', async () => {
      try {
        if (canShare) await navigator.share({ files });
        else files.forEach((f) => { const a = document.createElement('a'); a.href = URL.createObjectURL(f); a.download = f.name; document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 4000); });
        closeModal();
      } catch (e) { if (e && e.name !== 'AbortError') showToast('Could not save the photos.'); else closeModal(); }
    });
  });
}

// Opens the phone's own share sheet so photos can go to people or other apps. The photos are fetched first, then one tap on
// Share opens the sheet (phones only allow the sheet to open straight after a tap).
async function sharePhotos(list) {
  if (!navigator.share) { showToast('Sharing is not available in this browser. Use Save instead.'); return; }
  showToast(list.length === 1 ? 'Getting photo...' : `Getting ${list.length} photos...`);
  let files;
  try { files = await buildPhotoFiles(list); } catch (e) { showToast(e.message || 'Could not get the photos.'); return; }
  if (navigator.canShare && !navigator.canShare({ files })) { showToast('This browser cannot share these photos. Use Save instead.'); return; }
  const n = files.length;
  showModal(`
    <h3>${n === 1 ? '1 photo is' : `${n} photos are`} ready to share</h3>
    <p class="muted" style="margin:0 0 14px;">Tap Share to pick who or which app to send ${n === 1 ? 'it' : 'them'} to.</p>
    <div class="row-2"><button class="btn-outline" id="shCancel">Cancel</button><button class="btn-primary" id="shGo">Share</button></div>`, () => {
    document.getElementById('shCancel').addEventListener('click', closeModal);
    document.getElementById('shGo').addEventListener('click', async () => {
      try { await navigator.share({ files }); closeModal(); }
      catch (e) { if (e && e.name !== 'AbortError') showToast('Could not share the photos.'); else closeModal(); }
    });
  });
}

// --- Tab D: Settings ---
function renderSettingsTab(ws) {
  return `
    <div class="card">
      <h3>Trip Cover Photo</h3>
      ${ws.summary.coverPhotoUrl ? `<img src="${esc(ws.summary.coverPhotoUrl)}" style="width:100%; height:130px; object-fit:cover; border-radius:12px; margin-bottom:8px;" />` : ''}
      <button class="btn-outline" id="changeCoverBtn">Change Cover Photo</button>
    </div>

    <div class="card">
      <h3>Currency &amp; FX Rate Manager</h3>
      <p class="muted">Base currency: ${esc(ws.baseCurrency)}. Saving a rate updates every expense in that currency.</p>
      <div class="chips-wrap" style="margin-bottom:10px;">
        ${ws.activeCurrencies.map((c) => {
          const r = latestFxRate(ws.fxRateHistory, c, ws.baseCurrency);
          return `<span class="chip">${c === ws.baseCurrency ? `${c} (Base)` : `${c} · ${r}`}</span>`;
        }).join('')}
      </div>
      <div class="row-3">
        <div class="field"><label>Code (EUR)</label><input id="fxCodeIn" maxlength="3" placeholder="EUR" /></div>
        <div class="field"><label>1 = ? ${esc(ws.baseCurrency)}</label><input id="fxRateIn" type="number" step="0.0001" placeholder="1.09" /></div>
        <div class="field btn-field"><button class="btn-primary" id="saveFxBtn">Save</button></div>
      </div>
    </div>

    <div class="card">
      <h3>People &amp; Roster Manager</h3>
      <div class="chips-wrap" style="margin-bottom:10px;">
        ${ALL_PRESETS.map((p) => {
          const on = ws.roster.some((r) => (r.personId === p.personId || r.displayName === p.displayName) && r.active !== false);
          return `<button class="chip ${on ? 'active' : 'outline'} preset-person-btn" data-pid="${p.personId}">${on ? `${p.displayName} ✓` : `+ ${p.displayName}`}</button>`;
        }).join('')}
      </div>
      <div class="section-label" style="margin-top:4px;">On this trip</div>
      <div class="list" id="rosterList">
        ${ws.roster.filter((p) => p.active !== false).map((p) => {
          const partner = partnerTarget(p, ws.roster);
          const withThem = partnerHolder(p, ws.roster);
          const fixed = partner && DEFAULT_PARTNER_LINKS[p.personId] === partner.personId && !(p.linkedPartnerOf || '').trim();
          const sub = partner ? `Partner of ${esc(partner.displayName)}` : withThem ? `${esc(p.groupType)} · with ${esc(withThem.displayName)}` : esc(p.groupType);
          const opts = availablePartners(ws.roster, p.personId);
          return `<div class="row roster-row" data-pid="${esc(p.personId)}">
            ${avatar(p.displayName)}
            <div class="row-main"><div class="row-title">${esc(p.displayName)}</div><div class="row-sub">${sub}</div></div>
            ${p.groupType === 'Partner' && !fixed ? `<select class="roster-partner-sel" data-pid="${esc(p.personId)}" aria-label="Partner of">
              <option value="">Nobody</option>
              ${opts.map((o) => `<option value="${esc(o.personId)}" ${partner?.personId === o.personId ? 'selected' : ''}>${esc(o.displayName)}</option>`).join('')}
            </select>` : ''}
            <button class="btn-text roster-remove-btn" data-pid="${esc(p.personId)}" aria-label="Remove ${esc(p.displayName)} from trip">Remove</button>
          </div>`;
        }).join('')}
      </div>
      <div class="section-label" style="margin-top:14px;">Add someone new</div>
      <div class="field"><label>Name</label><input id="newPersonNameIn" /></div>
      <div class="field"><label>Partner of</label>
        <select id="newPersonPartnerSel">
          <option value="">Nobody</option>
          ${availablePartners(ws.roster).map((o) => `<option value="${esc(o.personId)}">${esc(o.displayName)}</option>`).join('')}
        </select>
      </div>
      <p class="muted" style="margin:0 0 8px; font-size:12px;">Only people on this trip without a partner yet are listed.</p>
      <button class="btn-primary" id="addCustomPersonBtn" style="width:100%;">Add to trip</button>
    </div>

    <div class="card">
      <h3>Share &amp; Sheet Info</h3>
      <div class="muted" style="font-size:11px;">Connected Google Sheet:</div>
      <div style="word-break:break-all; margin-bottom:10px; font-size:12px; color:var(--cobalt);">${esc(state.spreadsheetUrl)}</div>
      <button class="btn-outline" id="copyInviteBtn">Copy Friend Invite &amp; Sheet Link</button>
    </div>`;
}

function bindSettingsTab(ws) {
  document.getElementById('changeCoverBtn')?.addEventListener('click', () =>
    openImageModal(ws, 'Trip Cover Photo', ws.summary.coverPhotoUrl, '', async (url) => {
      const updatedSummary = { ...ws.summary, coverPhotoUrl: url };
      await saveSettingsAndIndex(ws, updatedSummary, ws.activeCurrencies, ws.fxRateHistory, ws.roster, 'Cover photo updated.');
    })
  );
  document.getElementById('saveFxBtn')?.addEventListener('click', async () => {
    const code = document.getElementById('fxCodeIn').value.trim().toUpperCase();
    const rate = Number(document.getElementById('fxRateIn').value);
    if (code.length !== 3 || !(rate > 0)) { showToast('Enter a valid 3-letter currency & positive rate.'); return; }
    const currencies = [...new Set([...ws.activeCurrencies, code])];
    const history = [...ws.fxRateHistory.filter((r) => r.currencyCode.toUpperCase() !== code), { effectiveTimestamp: new Date().toISOString(), currencyCode: code, rateToBase: rate }];
    const sheetWs = state.workspaces[ws.summary.tripId] || ws;
    const repriced = repriceEntries(sheetWs.expenses, code, ws.baseCurrency, rate);
    const changed = repriced.filter((e, i) => e !== sheetWs.expenses[i]);
    await saveSettingsAndIndex(ws, ws.summary, currencies, history, ws.roster,
      changed.length ? `Rate saved. ${plural(changed.length, 'expense', 'expenses')} updated.` : `FX rate saved: 1 ${code} = ${rate} ${ws.baseCurrency}`,
      changed.length ? { repriced, changed } : { repriced, changed: [] }, code, rate);
  });
  document.querySelectorAll('.preset-person-btn').forEach((btn) => {
    btn.addEventListener('click', async () => {
      const preset = ALL_PRESETS.find((p) => p.personId === btn.dataset.pid);
      if (!preset) return;
      const existing = ws.roster.find((r) => r.personId === preset.personId || r.displayName === preset.displayName);
      if (existing && existing.active !== false) return;
      await joinTrip(ws, existing, preset);
    });
  });
  document.querySelectorAll('.roster-partner-sel').forEach((sel) => {
    sel.addEventListener('change', async () => {
      const person = ws.roster.find((r) => r.personId === sel.dataset.pid);
      if (!person) return;
      const problem = joinProblem(person, sel.value, ws.roster);
      if (problem) { showToast(problem); render(); return; }
      await saveRosterOnly(ws, ws.roster.map((r) => r.personId === person.personId ? { ...r, linkedPartnerOf: sel.value } : r), 'Partner saved.');
    });
  });
  document.querySelectorAll('.roster-remove-btn').forEach((btn) => {
    btn.addEventListener('click', () => {
      const person = ws.roster.find((r) => r.personId === btn.dataset.pid);
      if (!person) return;
      if (ws.roster.filter((r) => r.active !== false).length <= 1) { showToast('A trip needs at least one person.'); return; }
      showModal(`
        <h3>Remove ${esc(person.displayName)} from this trip?</h3>
        <p class="muted">Their past expenses and payments stay exactly as they are, so everyone's balances don't change. They just won't show up when you add new expenses, and their partner spot opens up. You can add them back later.</p>
        <div class="row-2">
          <button class="btn-outline" id="rmCancel">Cancel</button>
          <button class="btn-primary" id="rmConfirm">Remove</button>
        </div>`, () => {
        document.getElementById('rmCancel').addEventListener('click', closeModal);
        document.getElementById('rmConfirm').addEventListener('click', async () => {
          closeModal();
          await saveRosterOnly(ws, ws.roster.map((r) => r.personId === person.personId ? { ...r, active: false } : r),
            `${person.displayName} removed from this trip. Past expenses and balances are unchanged.`);
        });
      });
    });
  });
  document.getElementById('addCustomPersonBtn')?.addEventListener('click', async () => {
    const name = document.getElementById('newPersonNameIn').value.trim();
    if (!name) return;
    const partnerId = document.getElementById('newPersonPartnerSel').value;
    const existing = ws.roster.find((r) => r.displayName === name);
    if (existing && existing.active !== false) { showToast(`${name} is already on this trip.`); return; }
    await joinTrip(ws, existing, {
      personId: `p_${name.toLowerCase().replace(/[^a-z0-9]/g, '')}_${uuid().slice(0, 4)}`,
      displayName: name, groupType: partnerId ? 'Partner' : 'Core', linkedPartnerOf: partnerId, active: true
    });
  });
  document.getElementById('copyInviteBtn')?.addEventListener('click', async () => {
    const txt = `Join our ${ws.summary.tripName} trip in QMAT Trips!\n1. Open https://donaldmfriend.github.io/qmat-trips-site/\n2. Sign in with Google and paste this Sheet URL:\n${state.spreadsheetUrl}`;
    await navigator.clipboard?.writeText(txt).catch(() => {});
    showToast('Invite instructions & Sheet link copied!');
  });
}

// --- Sheet Write Operations ---
async function saveSettingsAndIndex(ws, summary, currencies, fxHistory, roster, toastMsg, reprice = null, fxCode = null, fxRate = 0) {
  state.syncStatus = 'syncing'; render();
  try {
    await clearRange(state.spreadsheetId, `'${summary.settingsTabName}'!A1:F200`);
    await updateValues(state.spreadsheetId, `'${summary.settingsTabName}'!A1`, buildSettingsRows(summary, currencies, fxHistory, roster));
    const idxRows = await getValues(state.spreadsheetId, "'Trips_Index'!A1:A200");
    const rIdx = idxRows.findIndex((r) => (r[0] || '').trim() === summary.tripId);
    if (rIdx >= 1) {
      await updateValues(state.spreadsheetId, `'Trips_Index'!A${rIdx + 1}:L${rIdx + 1}`, [[
        summary.tripId, summary.tripName, summary.destination, dateCell(summary.startDate), dateCell(summary.endDate),
        summary.baseCurrency, summary.coverPhotoUrl, summary.driveFolderId,
        summary.expensesTabName, summary.agendaTabName, summary.settingsTabName, summary.status
      ]]);
    }
    if (reprice) {
      // Every sheet row in that currency is rewritten with the new rate, so formulas and balances follow.
      for (const e of reprice.changed) {
        await updateValues(state.spreadsheetId, `'${summary.expensesTabName}'!A${e.sheetRowNumber}`, [buildExpenseSheetRow(e, roster, e.sheetRowNumber)]);
      }
    }
    const sheetWs = state.workspaces[summary.tripId] || ws;
    state.workspaces[summary.tripId] = { ...sheetWs, summary, activeCurrencies: currencies, fxRateHistory: fxHistory, roster, expenses: reprice ? reprice.repriced : sheetWs.expenses };
    if (fxCode) {
      // Waiting entries take the new rate too, and are measured against the re-priced sheet rows.
      state.pendingOps = pqRebase(pqRepriceWaiting(state.pendingOps, summary.tripId, fxCode, summary.baseCurrency, fxRate), summary.tripId, reprice ? reprice.changed : []);
    }
    state.trips = state.trips.map((t) => t.tripId === summary.tripId ? summary : t);
    state.syncStatus = 'synced';
    showToast(toastMsg);
  } catch (e) {
    state.syncStatus = 'error'; showToast(e.message);
  }
  render();
}

async function addPersonAndExpand(ws, newPerson) {
  state.syncStatus = 'syncing'; render();
  try {
    const updatedRoster = [...ws.roster, newPerson];
    await clearRange(state.spreadsheetId, `'${ws.summary.settingsTabName}'!A1:F200`);
    await updateValues(state.spreadsheetId, `'${ws.summary.settingsTabName}'!A1`, buildSettingsRows(ws.summary, ws.activeCurrencies, ws.fxRateHistory, updatedRoster));

    const existingExp = await getValues(state.spreadsheetId, `'${ws.summary.expensesTabName}'!A1:AZ1000`, 'FORMULA');
    const totalCols = 12 + updatedRoster.length;
    const expandedExp = buildExpensesTopBlock(ws.summary.tripName, ws.baseCurrency, updatedRoster);
    for (let r = EXP_FIRST_DATA_ROW - 1; r < existingExp.length; r++) {
      const row = [...existingExp[r]];
      if (row.every((c) => !String(c).trim())) continue;
      while (row.length < totalCols) row.push('0.00');
      row[1] = dateCell(row[1]);
      expandedExp.push(row);
    }
    await clearRange(state.spreadsheetId, `'${ws.summary.expensesTabName}'!A1:AZ1000`);
    await updateValues(state.spreadsheetId, `'${ws.summary.expensesTabName}'!A1`, expandedExp);
    try {
      const ids = await getSheetMap(state.spreadsheetId);
      if (ids[ws.summary.expensesTabName] != null) await formatExpensesTab(state.spreadsheetId, ids[ws.summary.expensesTabName], updatedRoster.length);
    } catch (_) {}

    state.workspaces[ws.summary.tripId] = await loadWorkspace(ws.summary);
    state.syncStatus = 'synced';
    showToast(`${newPerson.displayName} added to trip & formulas!`);
  } catch (e) {
    state.syncStatus = 'error'; showToast(e.message);
  }
  render();
}

async function batchUpdateValues(spreadsheetId, data) {
  if (!data.length) return;
  return apiFetch(`${SHEETS_BASE}/${spreadsheetId}/values:batchUpdate`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ valueInputOption: 'USER_ENTERED', data: data.map((d) => ({ range: d.range, majorDimension: 'ROWS', values: d.values })) })
  });
}

async function saveAgendaDay(ws, day) {
  state.syncStatus = 'syncing'; render();
  try {
    const tab = ws.summary.agendaTabName;
    const grid = await getValues(state.spreadsheetId, `'${tab}'!A1:AZ400`);
    let layout = agendaLocate(grid);
    if (!layout) {
      await updateValues(state.spreadsheetId, `'${tab}'!A1`, [AGENDA_HEADERS]);
      layout = { headerRow: 0, headers: AGENDA_HEADERS, cols: Object.fromEntries(AGENDA_FIELDS.map((f, i) => [f, i])) };
    }
    let existing = -1;
    for (let r = layout.headerRow + 1; r < grid.length; r++) {
      if (agendaParseDate((grid[r] || [])[layout.cols.date ?? 0], ws.summary.startDate) === day.date) { existing = r; break; }
    }
    const rowNumber = existing >= 0 ? existing + 1 : Math.max(grid.length, layout.headerRow + 1) + 1;
    const writes = agendaCellWrites(layout, rowNumber, day, existing < 0);
    await batchUpdateValues(state.spreadsheetId, writes.map((w) => ({ range: `'${tab}'!${colLetters(w.column)}${w.row}`, values: [[w.value]] })));
    state.workspaces[ws.summary.tripId] = await loadWorkspace(ws.summary);
    state.syncStatus = 'synced';
    showToast(`Saved agenda for ${day.date}.`);
  } catch (e) {
    state.syncStatus = 'error'; showToast(e.message);
  }
  render();
}

// --- Modals ---
function showModal(html, bindFn) {
  const root = document.getElementById('modal-root');
  const dlg = html.includes('data-dialog') ? ' dialog' : '';
  root.innerHTML = `<div class="modal-backdrop${dlg}" id="modalBackdrop"><div class="modal-sheet">${html}</div></div>`;
  document.getElementById('modalBackdrop').addEventListener('click', (e) => {
    if (e.target.id === 'modalBackdrop') closeModal();
  });
  bindFn();
}

function closeModal() {
  document.getElementById('modal-root').innerHTML = '';
}

function openIdentityModal() {
  showModal(`
    <h3>Who are you in QMAT Trips?</h3>
    <div class="chips-wrap" style="margin-bottom:12px;">
      ${ALL_PRESETS.map((p) => `<button class="chip ${p.displayName === state.selectedIdentity ? 'active' : 'outline'} id-opt" data-name="${esc(p.displayName)}">${esc(p.displayName)}</button>`).join('')}
    </div>
    <div class="field"><label>Or custom name</label><input id="customIdIn" placeholder="Name" /></div>
    <div class="row-2">
      <button class="btn-outline" id="closeModBtn">Cancel</button>
      <button class="btn-primary" id="saveCustomIdBtn">Save</button>
    </div>`, () => {
    document.querySelectorAll('.id-opt').forEach((b) => b.addEventListener('click', () => {
      state.selectedIdentity = b.dataset.name; saveStored(); closeModal(); render();
    }));
    document.getElementById('closeModBtn').addEventListener('click', closeModal);
    document.getElementById('saveCustomIdBtn').addEventListener('click', () => {
      const v = document.getElementById('customIdIn').value.trim();
      if (v) { state.selectedIdentity = v; saveStored(); }
      closeModal(); render();
    });
  });
}

function openGlobalSettingsModal() {
  showModal(`
    <h3>Global Sheet &amp; Account</h3>
    <p class="muted">Signed in: <strong>${esc(state.session.email)}</strong></p>
    <p class="muted" style="word-break:break-all;">Sheet: ${esc(state.spreadsheetUrl)}</p>
    <button class="btn-outline" id="copySheetUrlBtn" style="margin-bottom:10px;">Copy Shareable Sheet URL</button>
    <div class="field"><label>Switch to another Sheet URL</label><input id="switchUrlIn" placeholder="https://docs.google.com/spreadsheets/d/..." /></div>
    <button class="btn-primary" id="switchSheetBtn" style="margin-bottom:8px;">Connect New Sheet</button>
    <button class="btn-outline" id="checkUpdatesWebBtn" style="margin-bottom:8px;">Check for Updates (v${APP_VERSION})</button>
    <div class="row-2">
      <button class="btn-outline" id="changeSheetBtn">Change Sheet</button>
      <button class="btn-outline" id="signOutBtn" style="color:var(--red);">Sign Out</button>
    </div>`, () => {
    document.getElementById('copySheetUrlBtn').addEventListener('click', async () => {
      await navigator.clipboard?.writeText(state.spreadsheetUrl).catch(() => {});
      showToast('Sheet URL copied!');
    });
    document.getElementById('switchSheetBtn').addEventListener('click', () => {
      const u = document.getElementById('switchUrlIn').value;
      closeModal(); connectMasterOrExisting(false, u);
    });
    document.getElementById('checkUpdatesWebBtn').addEventListener('click', () => {
      closeModal(); checkForWebUpdates(true);
    });
    document.getElementById('changeSheetBtn').addEventListener('click', () => {
      if (DEMO) { closeModal(); showToast('Not available in the demo.'); return; }
      state.spreadsheetId = ''; state.spreadsheetUrl = ''; saveStored(); closeModal(); render();
    });
    document.getElementById('signOutBtn').addEventListener('click', () => {
      if (DEMO) { closeModal(); showToast('Not available in the demo.'); return; }
      state.session = { email: '', displayName: '', accessToken: '', expiresAt: 0 };
      saveStored(); closeModal(); render();
    });
  });
}

function openCreateTripModal() {
  const today = new Date();
  const sDef = new Date(today.getTime() + 14 * 86400000).toISOString().slice(0, 10);
  const eDef = new Date(today.getTime() + 21 * 86400000).toISOString().slice(0, 10);
  const selectedIds = new Set(PRESET_CORE.map((p) => p.personId));

  showModal(`
    <h3>Create a New Trip</h3>
    <div class="field"><label>Trip Name</label><input id="ctName" placeholder="e.g., Madeira 2027" /></div>
    <div class="field"><label>Destination</label><input id="ctDest" placeholder="e.g., Funchal, Portugal" /></div>
    <div class="row-2">
      <div class="field"><label>Start Date</label><input id="ctStart" type="date" value="${sDef}" /></div>
      <div class="field"><label>End Date</label><input id="ctEnd" type="date" value="${eDef}" /></div>
    </div>
    <div class="row-3">
      <div class="field"><label>Base</label><input id="ctBase" value="USD" maxlength="3" /></div>
      <div class="field"><label>Trip FX</label><input id="ctFx" value="EUR" maxlength="3" /></div>
      <div class="field"><label>To Base</label><input id="ctRate" type="number" step="0.0001" value="1.09" /></div>
    </div>
    <div class="field"><label>Cover Photo URL (optional)</label><input id="ctCover" placeholder="https://..." /></div>
    <div class="field"><label>Friends &amp; Partners</label>
      <div class="chips-wrap" id="ctRosterChips">
        ${ALL_PRESETS.map((p) => `<button type="button" class="chip ${selectedIds.has(p.personId) ? 'active' : 'outline'}" data-pid="${p.personId}">${esc(p.displayName)}</button>`).join('')}
      </div>
    </div>
    <div class="row-2">
      <button class="btn-outline" id="ctCancelBtn">Cancel</button>
      <button class="btn-primary" id="ctSaveBtn">Create Trip</button>
    </div>`, () => {
    document.querySelectorAll('#ctRosterChips .chip').forEach((b) => {
      b.addEventListener('click', () => {
        if (selectedIds.has(b.dataset.pid)) selectedIds.delete(b.dataset.pid);
        else selectedIds.add(b.dataset.pid);
        b.classList.toggle('active'); b.classList.toggle('outline');
      });
    });
    document.getElementById('ctCancelBtn').addEventListener('click', closeModal);
    document.getElementById('ctSaveBtn').addEventListener('click', async () => {
      const tripName = document.getElementById('ctName').value.trim();
      const destination = document.getElementById('ctDest').value.trim();
      const startDate = document.getElementById('ctStart').value;
      const endDate = document.getElementById('ctEnd').value;
      const baseCurrency = document.getElementById('ctBase').value.trim().toUpperCase() || 'USD';
      const extraCurrency = document.getElementById('ctFx').value.trim().toUpperCase();
      const extraRate = Number(document.getElementById('ctRate').value) || 1;
      const coverPhotoUrl = document.getElementById('ctCover').value.trim();
      const roster = ALL_PRESETS.filter((p) => selectedIds.has(p.personId));
      if (!tripName || !roster.length) { showToast('Enter trip name and select at least one person.'); return; }

      closeModal();
      state.syncStatus = 'syncing'; render();
      try {
        const tripId = uuid().slice(0, 8);
        const existingTabs = await getSheetMap(state.spreadsheetId);
        const names = buildTabNames(tripName, existingTabs);
        const expTab = names.expenses, agTab = names.agenda, setTab = names.settings, phTab = names.photos;
        let folderId = '';
        try {
          const root = await ensureDriveFolder('QMAT Trips Photos');
          folderId = await ensureDriveFolder(tripName, root);
        } catch (_) {}
        const summary = {
          tripId, tripName, destination, startDate, endDate, baseCurrency, coverPhotoUrl,
          driveFolderId: folderId, expensesTabName: expTab, agendaTabName: agTab,
          settingsTabName: setTab, photosTabName: phTab, status: 'Active'
        };
        const tabIds = await ensureTabsExist(state.spreadsheetId, [setTab, expTab, agTab, phTab]);
        const currencies = [...new Set([baseCurrency, ...(extraCurrency.length === 3 ? [extraCurrency] : [])])];
        const now = new Date().toISOString();
        const rates = [{ effectiveTimestamp: now, currencyCode: baseCurrency, rateToBase: 1.0 }];
        if (extraCurrency.length === 3 && extraCurrency !== baseCurrency && extraRate > 0) {
          rates.push({ effectiveTimestamp: now, currencyCode: extraCurrency, rateToBase: extraRate });
        }
        await updateValues(state.spreadsheetId, `'${setTab}'!A1`, buildSettingsRows(summary, currencies, rates, roster));
        const settingsGrid = buildSettingsRows(summary, currencies, rates, roster);
        await updateValues(state.spreadsheetId, `'${expTab}'!A1`, buildExpensesTopBlock(tripName, baseCurrency, roster));
        const days = enumerateDays(startDate, endDate);
        const agRows = agendaInitialRows(startDate, endDate);
        await updateValues(state.spreadsheetId, `'${agTab}'!A1`, agRows);
        await updateValues(state.spreadsheetId, `'${phTab}'!A1:H1`, [['PhotoID', 'UploadedAt', 'UploadedBy', 'DayDate', 'Caption', 'DriveFileId', 'ImageUrl', 'MimeType']]);
        await appendValues(state.spreadsheetId, "'Trips_Index'!A:L", [[
          summary.tripId, summary.tripName, summary.destination, dateCell(summary.startDate), dateCell(summary.endDate),
          summary.baseCurrency, summary.coverPhotoUrl, summary.driveFolderId,
          summary.expensesTabName, summary.agendaTabName, summary.settingsTabName, summary.status
        ]]);
        await formatTripTabsQuietly(summary, roster, settingsGrid);
        await refreshAllTrips();
        state.activeTripId = summary.tripId;
        showToast(`Created ${tripName}!`);
      } catch (e) {
        state.syncStatus = 'error'; showToast(e.message);
      }
      render();
    });
  });
}

function openExpenseModal(ws, existing, prefill, defaultType) {
  // People removed from the trip aren't offered for new entries, but stay on entries they were already part of
  // (and on a settle-up payment that involves them).
  const pickRoster = ws.roster.filter((p) => p.active !== false
    || existing?.paidByPersonId === p.personId || (existing?.allocationsByPersonId?.[p.personId] || 0) > 0
    || prefill?.fromPersonId === p.personId || prefill?.toPersonId === p.personId);
  let type = existing ? existing.type : prefill ? 'PAYMENT' : (defaultType || 'EXPENSE');
  let splitMode = existing ? existing.splitMode : (type === 'PAYMENT' ? 'DIRECT_PAYMENT' : 'EQUAL');
  let paidBy = existing
    ? (ws.roster.find((p) => p.personId === existing.paidByPersonId || p.displayName === existing.paidByName) || ws.roster[0])
    : prefill
      ? (ws.roster.find((p) => p.personId === prefill.fromPersonId) || ws.roster[0])
      : (ws.roster.find((p) => p.displayName.toLowerCase() === state.selectedIdentity.toLowerCase()) || ws.roster[0]);
  const defaultRecipient = (pickRoster.find((p) => p.personId !== paidBy.personId) || pickRoster[0])?.personId;
  const benSet = new Set(
    existing ? Object.entries(existing.allocationsByPersonId).filter(([, v]) => v > 0).map(([k]) => k)
      : prefill ? [prefill.toPersonId]
      : type === 'PAYMENT' ? (defaultRecipient ? [defaultRecipient] : [])
      : pickRoster.map((p) => p.personId)
  );
  const customMap = { ...(existing?.allocationsByPersonId || {}) };
  const initCurrency = existing?.currency || ws.baseCurrency;
  const initFx = existing?.fxRateToBase || latestFxRate(ws.fxRateHistory, initCurrency, ws.baseCurrency);

  showModal(`
    <div data-dialog style="display:flex; justify-content:space-between; align-items:center;">
      <h3 id="expModalTitle" style="margin:0;">${existing ? 'Edit entry' : type === 'PAYMENT' ? 'Add payment' : 'Add expense'}</h3>
      ${existing ? `<button class="btn-outline btn-sm" id="delExpBtn" style="color:var(--red);">Delete</button>` : ''}
    </div>
    <div class="seg" style="margin-top:10px;">
      <button id="mTypeExp" class="${type === 'EXPENSE' ? 'active' : ''}">Expense</button>
      <button id="mTypePay" class="${type === 'PAYMENT' ? 'active' : ''}">Payment</button>
    </div>
    <div class="row-2 amt-row">
      <div class="field"><label>Amount</label><input id="expAmt" type="number" inputmode="decimal" step="0.01" value="${existing ? existing.originalAmount : prefill ? prefill.amount : ''}" /></div>
      <div class="field"><label>Currency</label><select id="expCurr">${ws.activeCurrencies.map((c) => `<option value="${c}" ${c === initCurrency ? 'selected' : ''}>${c}</option>`).join('')}</select></div>
    </div>
    <div class="field" id="fxRow" style="${initCurrency === ws.baseCurrency ? 'display:none;' : ''}">
      <label>1 <span id="fxCurrLbl">${initCurrency}</span> = ? ${esc(ws.baseCurrency)}</label>
      <input id="expFx" type="number" step="0.0001" value="${initFx}" />
    </div>
    <div>
      <div class="field"><label>Title / Description</label><input id="expTitle" value="${esc(existing?.title || (prefill ? `Settle up: ${prefill.fromName} → ${prefill.toName}` : ''))}" placeholder="e.g., Ponta do Sol Dinner" /></div>
      <div class="field"><label>Date</label><input id="expDate" type="date" value="${existing?.date || new Date().toISOString().slice(0, 10)}" /></div>
    </div>
    <div class="field" id="catRow" style="${type === 'PAYMENT' ? 'display:none;' : ''}">
      <label>Category</label>
      <select id="expCat">${CATEGORIES.map((c) => `<option ${c === existing?.category ? 'selected' : ''}>${c}</option>`).join('')}</select>
    </div>
    <div class="field"><label>Who paid</label>
      <div class="chips-wrap" id="paidByChips">${pickRoster.map((p) => `<button type="button" class="chip ${p.personId === paidBy.personId ? 'active' : 'outline'}" data-pid="${p.personId}">${esc(p.displayName)}</button>`).join('')}</div>
    </div>
    <div class="field"><label id="benLbl">${type === 'PAYMENT' ? 'Paid to' : 'Split With'}</label>
      <div class="chips-wrap" id="benChips">${pickRoster.map((p) => `<button type="button" class="chip ${benSet.has(p.personId) ? 'active' : 'outline'}" data-pid="${p.personId}">${esc(p.displayName)}</button>`).join('')}</div>
    </div>
    <div class="field" id="splitModeRow" style="${type === 'PAYMENT' ? 'display:none;' : ''}">
      <label>Split Mode</label>
      <select id="expSplitMode">
        <option value="EQUAL" ${splitMode === 'EQUAL' ? 'selected' : ''}>Equal</option>
        <option value="EXACT_AMOUNTS" ${splitMode === 'EXACT_AMOUNTS' ? 'selected' : ''}>Exact Amounts (${esc(ws.baseCurrency)})</option>
        ${splitMode === 'SHARES' ? `<option value="SHARES" selected>Shares (1x, 2x)</option>` : ''}
        <option value="PERCENTAGES" ${splitMode === 'PERCENTAGES' ? 'selected' : ''}>Percentages (%)</option>
      </select>
    </div>
    <div id="customSplitInputs"></div>
    <div class="field"><label>Notes (optional)</label><input id="expNotes" value="${esc(existing?.notes || '')}" /></div>
    <div class="dialog-actions">
      <button class="btn-text" id="expCancelBtn">Cancel</button>
      <button class="btn-primary" id="expSaveBtn">Save</button>
    </div>`, () => {
    const renderCustom = () => {
      const box = document.getElementById('customSplitInputs');
      if (type === 'PAYMENT' || splitMode === 'EQUAL') { box.innerHTML = ''; return; }
      box.innerHTML = [...benSet].map((pid) => {
        const nm = ws.roster.find((p) => p.personId === pid)?.displayName || pid;
        return `<div class="field"><label>${esc(nm)} (${splitMode === 'PERCENTAGES' ? '%' : splitMode === 'SHARES' ? 'shares' : ws.baseCurrency})</label>
          <input class="custom-split-in" data-pid="${pid}" type="number" step="0.01" value="${customMap[pid] ?? ''}" /></div>`;
      }).join('');
      box.querySelectorAll('.custom-split-in').forEach((inp) => inp.addEventListener('input', () => { customMap[inp.dataset.pid] = inp.value; }));
    };
    renderCustom();

    document.getElementById('mTypeExp').addEventListener('click', () => {
      type = 'EXPENSE'; if (splitMode === 'DIRECT_PAYMENT') splitMode = 'EQUAL';
      document.getElementById('mTypeExp').classList.add('active');
      document.getElementById('mTypePay').classList.remove('active');
      if (!existing) document.getElementById('expModalTitle').textContent = 'Add expense';
      document.getElementById('catRow').style.display = '';
      document.getElementById('splitModeRow').style.display = '';
      document.getElementById('benLbl').textContent = 'Split With';
      if (!existing && benSet.size <= 1) {
        pickRoster.forEach((p) => benSet.add(p.personId));
        document.querySelectorAll('#benChips .chip').forEach((x) => {
          const on = benSet.has(x.dataset.pid);
          x.classList.toggle('active', on);
          x.classList.toggle('outline', !on);
        });
      }
      renderCustom();
    });
    document.getElementById('mTypePay').addEventListener('click', () => {
      type = 'PAYMENT'; splitMode = 'DIRECT_PAYMENT';
      document.getElementById('mTypePay').classList.add('active');
      document.getElementById('mTypeExp').classList.remove('active');
      if (!existing) document.getElementById('expModalTitle').textContent = 'Add payment';
      document.getElementById('catRow').style.display = 'none';
      document.getElementById('splitModeRow').style.display = 'none';
      document.getElementById('benLbl').textContent = 'Paid to';
      if (benSet.size !== 1) {
        const target = [...benSet].find((id) => id !== paidBy.personId)
          || (pickRoster.find((p) => p.personId !== paidBy.personId) || pickRoster[0])?.personId;
        benSet.clear();
        if (target) benSet.add(target);
        document.querySelectorAll('#benChips .chip').forEach((x) => {
          const on = benSet.has(x.dataset.pid);
          x.classList.toggle('active', on);
          x.classList.toggle('outline', !on);
        });
      }
      renderCustom();
    });
    document.getElementById('expCurr').addEventListener('change', (e) => {
      const c = e.target.value;
      document.getElementById('fxCurrLbl').textContent = c;
      document.getElementById('fxRow').style.display = c === ws.baseCurrency ? 'none' : '';
      document.getElementById('expFx').value = latestFxRate(ws.fxRateHistory, c, ws.baseCurrency);
    });
    document.getElementById('expSplitMode').addEventListener('change', (e) => { splitMode = e.target.value; renderCustom(); });
    document.querySelectorAll('#paidByChips .chip').forEach((b) => b.addEventListener('click', () => {
      paidBy = ws.roster.find((p) => p.personId === b.dataset.pid);
      document.querySelectorAll('#paidByChips .chip').forEach((x) => { x.classList.toggle('active', x === b); x.classList.toggle('outline', x !== b); });
    }));
    document.querySelectorAll('#benChips .chip').forEach((b) => b.addEventListener('click', () => {
      if (type === 'PAYMENT') {
        benSet.clear(); benSet.add(b.dataset.pid);
        document.querySelectorAll('#benChips .chip').forEach((x) => { x.classList.toggle('active', x === b); x.classList.toggle('outline', x !== b); });
      } else {
        if (benSet.has(b.dataset.pid)) benSet.delete(b.dataset.pid); else benSet.add(b.dataset.pid);
        b.classList.toggle('active'); b.classList.toggle('outline');
      }
      renderCustom();
    }));
    document.getElementById('expCancelBtn').addEventListener('click', closeModal);
    document.getElementById('delExpBtn')?.addEventListener('click', () => {
      closeModal();
      const tripId = ws.summary.tripId;
      const sheetEntry = (state.workspaces[tripId]?.expenses || []).find((x) => x.entryId === existing.entryId) || null;
      state.pendingOps = pqEnqueueDelete(state.pendingOps, tripId, existing, sheetEntry, Date.now(), uuid());
      saveStored(); render();
      syncPending('Entry deleted.');
    });

    document.getElementById('expSaveBtn').addEventListener('click', () => {
      const origAmt = Number(document.getElementById('expAmt').value);
      const curr = document.getElementById('expCurr').value;
      const fx = curr === ws.baseCurrency ? 1.0 : (Number(document.getElementById('expFx').value) || 1.0);
      const baseAmt = roundCents(origAmt * fx);
      if (!(origAmt > 0)) { showToast('Enter a positive amount.'); return; }
      let allocations;
      try {
        allocations = computeSplitAllocations(baseAmt, type === 'PAYMENT' ? 'DIRECT_PAYMENT' : splitMode, [...benSet], customMap);
      } catch (e) { showToast(e.message); return; }

      const entry = {
        entryId: existing?.entryId || uuid(),
        date: document.getElementById('expDate').value,
        type,
        title: document.getElementById('expTitle').value.trim() || (type === 'PAYMENT' ? 'Payment' : 'Expense'),
        category: type === 'PAYMENT' ? 'Settlement' : document.getElementById('expCat').value,
        paidByPersonId: paidBy.personId,
        paidByName: paidBy.displayName,
        originalAmount: roundCents(origAmt),
        currency: curr,
        fxRateToBase: fx,
        baseAmount: baseAmt,
        splitMode: type === 'PAYMENT' ? 'DIRECT_PAYMENT' : splitMode,
        notes: document.getElementById('expNotes').value.trim(),
        allocationsByPersonId: allocations
      };

      // Kept on the phone first, so nothing is lost without signal; sent to the sheet right after.
      closeModal();
      const tripId = ws.summary.tripId;
      const sheetEntry = (state.workspaces[tripId]?.expenses || []).find((x) => x.entryId === entry.entryId) || null;
      state.pendingOps = pqEnqueueSave(state.pendingOps, tripId, entry, sheetEntry, Date.now(), uuid());
      saveStored(); render();
      syncPending(type === 'PAYMENT' ? 'Payment recorded.' : 'Expense saved.');
    });
  });
}

function openEditDayModal(ws, day) {
  showModal(`
    <h3>Edit Day ${day.dayNumber} (${formatShortDate(day.date)})</h3>
    <div class="field"><label>Location</label><input id="edLocation" value="${esc(day.location)}" /><div class="muted" style="font-size:12px; margin-top:4px;">Several places? Separate them with / or commas.</div></div>
    <div class="field"><label>Activities</label><textarea id="edActivities" rows="3">${esc(day.activities)}</textarea></div>
    <div class="field"><label>Accommodations</label><textarea id="edStay" rows="2">${esc(day.accommodations)}</textarea></div>
    <div class="field"><label>Notes</label><textarea id="edNotes" rows="2">${esc(day.notes)}</textarea></div>
    <div class="row-2">
      <button class="btn-outline" id="edCancel">Cancel</button>
      <button class="btn-primary" id="edSave">Save to Sheet</button>
    </div>`, () => {
    document.getElementById('edCancel').addEventListener('click', closeModal);
    document.getElementById('edSave').addEventListener('click', () => {
      const updated = {
        ...day,
        location: document.getElementById('edLocation').value.trim(),
        activities: document.getElementById('edActivities').value.trim(),
        accommodations: document.getElementById('edStay').value.trim(),
        notes: document.getElementById('edNotes').value.trim()
      };
      closeModal(); saveAgendaDay(ws, updated);
    });
  });
}

function openImageModal(ws, title, initialUrl, defaultQuery, onConfirm) {
  showModal(`
    <h3>${esc(title)}</h3>
    <div class="field"><label>Image URL</label><input id="imgUrlIn" value="${esc(initialUrl)}" placeholder="https://..." /></div>
    <div class="row-2" style="margin-bottom:10px;">
      <a class="btn-outline" style="text-align:center; text-decoration:none;" target="_blank" rel="noopener noreferrer" href="${defaultQuery ? `https://www.google.com/search?tbm=isch&q=${encodeURIComponent(defaultQuery)}` : 'https://www.google.com/imghp?hl=en'}">Search Google Images</a>
      <button type="button" class="btn-outline" id="imgUpBtn">Upload Photo</button>
      <input type="file" id="imgUpIn" accept="image/jpeg,image/png,image/webp,image/heic,image/heif" class="hidden" />
    </div>
    <p class="muted" style="margin:0 0 8px; font-size:13px;">To use a picture from Google: open one, press and hold it, choose Copy image address, come back here and tap Paste.</p>
    <button type="button" class="btn-outline" id="imgPasteBtn" style="width:100%; margin-bottom:10px;">Paste copied link</button>
    <div style="height:140px; border-radius:12px; background:var(--ice); overflow:hidden; margin-bottom:12px; display:flex; align-items:center; justify-content:center;">
      <img id="imgPrev" src="${esc(initialUrl)}" style="width:100%; height:100%; object-fit:cover; ${initialUrl ? '' : 'display:none;'}" />
    </div>
    <div class="row-2">
      <button class="btn-outline" id="imgCancel">Cancel</button>
      <button class="btn-primary" id="imgSave">Save Image</button>
    </div>`, () => {
    const inp = document.getElementById('imgUrlIn');
    const prev = document.getElementById('imgPrev');
    inp.addEventListener('input', () => { prev.src = inp.value; prev.style.display = inp.value ? '' : 'none'; });
    document.getElementById('imgUpBtn').addEventListener('click', () => document.getElementById('imgUpIn').click());
    document.getElementById('imgPasteBtn').addEventListener('click', async () => {
      try {
        const t = (await navigator.clipboard.readText() || '').trim();
        if (!/^https?:\/\//i.test(t)) { showToast('Copy an image address first, then tap Paste.'); return; }
        inp.value = t; prev.src = t; prev.style.display = '';
      } catch (_) { showToast('Press and hold the box above and choose Paste.'); }
    });
    document.getElementById('imgUpIn').addEventListener('change', async (ev) => {
      const f = ev.target.files?.[0]; if (!f) return;
      if ((f.type || '').startsWith('video/')) { showToast('Only photos are allowed in QMAT Trips.'); return; }
      try {
        showToast('Uploading image...');
        const up = await uploadToTripOrPersonalFolder(ws.summary.driveFolderId, ws.summary.tripName, f.name, f.type || 'image/jpeg', f);
        inp.value = up.imageUrl; prev.src = up.imageUrl; prev.style.display = '';
      } catch (e) { showToast(e.message); }
    });
    document.getElementById('imgCancel').addEventListener('click', closeModal);
    document.getElementById('imgSave').addEventListener('click', async () => {
      let u = inp.value.trim();
      const btn = document.getElementById('imgSave');
      // A picture from the web is copied into the trip's Drive folder when the site allows it, so the link keeps working.
      if (/^https?:\/\//i.test(u) && !/drive\.google\.com|googleusercontent\.com/i.test(u)) {
        btn.disabled = true; btn.textContent = 'Saving...';
        try {
          const ctl = new AbortController(); const timer = setTimeout(() => ctl.abort(), 9000);
          const r = await fetch(u, { signal: ctl.signal }); clearTimeout(timer);
          const blob = r.ok ? await r.blob() : null;
          if (blob && blob.type.startsWith('image/') && blob.size < 15000000) {
            const ext = blob.type.includes('png') ? 'png' : blob.type.includes('webp') ? 'webp' : 'jpg';
            const up = await uploadToTripOrPersonalFolder(ws.summary.driveFolderId, ws.summary.tripName, `cover_${Date.now()}.${ext}`, blob.type, blob);
            u = up.imageUrl;
          }
        } catch (_) { /* the site doesn't allow copying: keep the original link */ }
      }
      closeModal(); onConfirm(u);
    });
  });
}

// Uploads straight away: no caption, no day picker. The photo goes under the day it was taken (camera date);
// a photo with no date in the file is filed as Undated.
async function uploadTripPhoto(ws, file) {
  state.syncStatus = 'syncing'; render();
  try {
    const dayDate = await photoTakenDay(file);
    const { fileId, imageUrl } = await uploadToTripOrPersonalFolder(ws.summary.driveFolderId, ws.summary.tripName, file.name, file.type || 'image/jpeg', file);
    const photo = {
      photoId: uuid().slice(0, 8), uploadedAt: new Date().toISOString(),
      uploadedBy: state.selectedIdentity || state.session.displayName,
      dayDate, caption: '', driveFileId: fileId, imageUrl, mimeType: file.type || 'image/jpeg'
    };
    await appendValues(state.spreadsheetId, `'${ws.summary.photosTabName}'!A:H`, [[
      photo.photoId, textCell(photo.uploadedAt), photo.uploadedBy, dateCell(photo.dayDate), photo.caption, photo.driveFileId, photo.imageUrl, photo.mimeType
    ]]);
    const sheetWs = state.workspaces[ws.summary.tripId] || ws;
    state.workspaces[ws.summary.tripId] = { ...sheetWs, photos: [photo, ...sheetWs.photos] };
    state.syncStatus = 'synced'; showToast('Photo uploaded!');
  } catch (e) { state.syncStatus = 'error'; showToast(e.message); }
  render();
}

// Pinch to zoom, drag to pan, double-tap to zoom, drag a photo up or down (or tap the black space) to close.
function attachPhotoZoom(slide, img, opts) {
  let s = 1, tx = 0, ty = 0, dragY = 0;
  let mode = 'idle'; // idle | undecided | pan | pinch | dismiss | ignore
  let sx = 0, sy = 0, lx = 0, ly = 0, t0 = 0, totalMoved = 0;
  let pinch = null, lastTap = 0;
  const MAX = 5;
  const apply = (animate) => {
    img.style.transition = animate ? 'transform 0.2s ease-out' : 'none';
    img.style.transform = `translate(${tx}px, ${ty + dragY}px) scale(${s})`;
  };
  const centre = () => { const r = slide.getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height / 2, w: r.width, h: r.height }; };
  const clamp = () => {
    const c = centre();
    const mx = Math.max(0, (c.w * s - c.w) / 2), my = Math.max(0, (c.h * s - c.h) / 2);
    tx = Math.max(-mx, Math.min(mx, tx)); ty = Math.max(-my, Math.min(my, ty));
  };
  const setScale = (ns, nx, ny) => {
    s = ns; tx = nx; ty = ny;
    if (s <= 1.001) { s = 1; tx = 0; ty = 0; }
    clamp();
    slide.classList.toggle('pv-zoomed', s > 1.01);
    opts.onZoomChange(s > 1.01);
    apply(false);
  };
  const dist = (t) => Math.hypot(t[0].clientX - t[1].clientX, t[0].clientY - t[1].clientY);
  const mid = (t) => ({ x: (t[0].clientX + t[1].clientX) / 2, y: (t[0].clientY + t[1].clientY) / 2 });
  slide.addEventListener('touchstart', (e) => {
    if (e.touches.length >= 2) {
      const c = centre(), m = mid(e.touches);
      pinch = { d: dist(e.touches), s, tx, ty, rx: m.x - c.x, ry: m.y - c.y };
      mode = 'pinch';
    } else if (e.touches.length === 1) {
      sx = lx = e.touches[0].clientX; sy = ly = e.touches[0].clientY; t0 = Date.now(); totalMoved = 0;
      mode = s > 1.01 ? 'pan' : 'undecided';
    }
  }, { passive: true });
  slide.addEventListener('touchmove', (e) => {
    if (mode === 'pinch' && e.touches.length >= 2 && pinch) {
      e.preventDefault();
      const c = centre(), m = mid(e.touches);
      const ns = Math.max(1, Math.min(MAX, pinch.s * dist(e.touches) / pinch.d));
      const ratio = ns / pinch.s;
      const rx = m.x - c.x, ry = m.y - c.y;
      setScale(ns, rx - ratio * (pinch.rx - pinch.tx), ry - ratio * (pinch.ry - pinch.ty));
      return;
    }
    if (e.touches.length !== 1) return;
    const x = e.touches[0].clientX, y = e.touches[0].clientY;
    const dx = x - lx, dy = y - ly; lx = x; ly = y;
    totalMoved = Math.max(totalMoved, Math.hypot(x - sx, y - sy));
    if (mode === 'pan') { e.preventDefault(); setScale(s, tx + dx, ty + dy); }
    else if (mode === 'undecided' && totalMoved > 8) {
      mode = Math.abs(y - sy) > Math.abs(x - sx) ? 'dismiss' : 'ignore';
      if (mode === 'dismiss') dragY = y - sy;
    } else if (mode === 'dismiss') { e.preventDefault(); dragY += dy; }
    if (mode === 'dismiss') { apply(false); opts.onDragY(dragY); }
  }, { passive: false });
  const finish = (e) => {
    if (e.touches && e.touches.length > 0) {
      // One finger left after a pinch: carry on panning with it.
      if (mode === 'pinch') { lx = e.touches[0].clientX; ly = e.touches[0].clientY; mode = s > 1.01 ? 'pan' : 'ignore'; }
      return;
    }
    if (mode === 'dismiss') {
      if (Math.abs(dragY) > 110) { opts.onClose(); return; }
      dragY = 0; apply(true); opts.onDragY(0);
    } else if (mode === 'undecided' && totalMoved < 10 && Date.now() - t0 < 350 && e.type === 'touchend') {
      const ct = e.changedTouches[0];
      const onPhoto = document.elementFromPoint(ct.clientX, ct.clientY) === img;
      if (!onPhoto) { opts.onClose(); return; }
      const now = Date.now();
      if (now - lastTap < 300) {
        lastTap = 0;
        if (s > 1.05) setScale(1, 0, 0);
        else { const c = centre(); const rx = ct.clientX - c.x, ry = ct.clientY - c.y; setScale(2.5, rx - (rx - tx) * 2.5, ry - (ry - ty) * 2.5); }
        apply(true);
      } else lastTap = now;
    }
    if (s < 1.02 && s !== 1) { setScale(1, 0, 0); apply(true); }
    mode = 'idle';
  };
  slide.addEventListener('touchend', finish, { passive: true });
  slide.addEventListener('touchcancel', finish, { passive: true });
  // Mouse and trackpad: click the black space to close.
  slide.addEventListener('click', (e) => { if (e.target !== img && !('ontouchstart' in window)) opts.onClose(); });
  return { reset: () => { dragY = 0; setScale(1, 0, 0); apply(false); } };
}

// Full-screen viewer. Swipe left and right between photos, pinch or double-tap to zoom, drag up or down (or tap the black space) to close.
function openPhotoViewerModal(photos, startIndex, opts = {}) {
  const root = document.getElementById('modal-root');
  const dlUrl = (p) => p.driveFileId ? `https://drive.google.com/uc?export=download&id=${p.driveFileId}` : p.imageUrl;
  root.innerHTML = `
    <div class="photo-viewer" id="photoViewer">
      <div class="pv-top">
        <button class="pv-btn" id="pvClose" aria-label="Close">${icon('back')}</button>
        <div class="pv-count" id="pvCount"></div>
        <div class="pv-actions">
          <button class="pv-btn" id="pvInfo" aria-label="Photo details">${icon('info')}</button>
          ${opts.onShare ? `<button class="pv-btn" id="pvShare" aria-label="Share photo">${icon('share')}</button>` : ''}
          <a class="pv-btn" id="pvDownload" href="#" target="_blank" rel="noopener noreferrer" download aria-label="Download photo">${icon('download')}</a>
          ${opts.onDelete ? `<button class="pv-btn" id="pvDelete" aria-label="Delete photo">${icon('trash')}</button>` : ''}
        </div>
      </div>
      <div class="pv-track" id="pvTrack">
        ${photos.map((p) => `<div class="pv-slide"><img src="${esc(p.imageUrl)}" alt="Trip photo" loading="lazy" /></div>`).join('')}
      </div>
      <div class="pv-meta" id="pvMeta"></div>
    </div>`;
  const track = document.getElementById('pvTrack');
  const viewer = document.getElementById('photoViewer');
  let current = startIndex;
  let showInfo = false, confirming = false;
  const zoomers = [];
  track.querySelectorAll('.pv-slide').forEach((slide) => {
    zoomers.push(attachPhotoZoom(slide, slide.querySelector('img'), {
      onZoomChange: (z) => track.classList.toggle('pv-locked', z),
      onDragY: (dy) => {
        const a = 1 - Math.min(1, Math.abs(dy) / (window.innerHeight * 0.6));
        viewer.style.background = `rgba(0,0,0,${a})`;
        viewer.classList.toggle('pv-dragging', dy !== 0);
      },
      onClose: () => close()
    }));
  });
  const update = () => {
    const p = photos[current];
    document.getElementById('pvCount').textContent = `${current + 1} of ${photos.length}`;
    document.getElementById('pvDownload').href = dlUrl(p);
    const meta = document.getElementById('pvMeta');
    meta.className = 'pv-meta' + (showInfo && !confirming ? ' pv-meta-info' : '');
    if (confirming) {
      meta.innerHTML = `<div class="pv-confirm"><span>Delete this photo for everyone on the trip?</span><button class="pv-pill" id="pvKeep">Keep</button><button class="pv-pill pv-pill-danger" id="pvDoDelete">Delete</button></div>`;
      document.getElementById('pvKeep').addEventListener('click', () => { confirming = false; update(); });
      document.getElementById('pvDoDelete').addEventListener('click', () => { const ph = photos[current]; close(); opts.onDelete(ph); });
    } else if (showInfo) {
      const added = p.uploadedAt ? new Date(p.uploadedAt) : null;
      const addedTxt = added && !isNaN(added) ? added.toLocaleString('en-US', { month: 'short', day: 'numeric', year: 'numeric', hour: 'numeric', minute: '2-digit' }) : '';
      meta.innerHTML = `<div class="pv-info">
        <div><span>Added by</span><b>${esc(p.uploadedBy || 'Unknown')}</b></div>
        ${addedTxt ? `<div><span>Added</span><b>${esc(addedTxt)}</b></div>` : ''}
        <div><span>Day</span><b>${esc(p.dayDate ? formatFullDate(p.dayDate) : 'Undated')}</b></div>
        <div><span>Type</span><b>${esc(((p.mimeType || '').split('/')[1] || 'photo').toUpperCase())}</b></div>
      </div>`;
    } else {
      meta.textContent = [p.uploadedBy ? `By ${p.uploadedBy}` : '', p.dayDate ? formatShortDate(p.dayDate) : ''].filter(Boolean).join(' · ');
    }
  };
  const goTo = (i, smooth) => {
    current = Math.max(0, Math.min(photos.length - 1, i));
    track.scrollTo({ left: current * track.clientWidth, behavior: smooth ? 'smooth' : 'auto' });
    update();
  };
  const onKey = (ev) => {
    if (ev.key === 'ArrowRight') goTo(current + 1, true);
    else if (ev.key === 'ArrowLeft') goTo(current - 1, true);
    else if (ev.key === 'Escape') close();
  };
  const close = () => { document.removeEventListener('keydown', onKey); closeModal(); };
  document.addEventListener('keydown', onKey);
  document.getElementById('pvClose').addEventListener('click', close);
  document.getElementById('pvInfo').addEventListener('click', () => { showInfo = !showInfo; confirming = false; update(); });
  document.getElementById('pvDelete')?.addEventListener('click', () => { confirming = true; update(); });
  document.getElementById('pvShare')?.addEventListener('click', () => { const ph = photos[current]; close(); opts.onShare(ph); });
  let ticking = false;
  track.addEventListener('scroll', () => {
    if (ticking) return;
    ticking = true;
    requestAnimationFrame(() => {
      ticking = false;
      const i = Math.round(track.scrollLeft / Math.max(1, track.clientWidth));
      if (i !== current && i >= 0 && i < photos.length) { zoomers[current] && zoomers[current].reset(); current = i; update(); }
    });
  });
  viewer.addEventListener('click', (e) => { if (e.target === viewer) close(); });
  goTo(startIndex, false);
}

function compareSemver(a, b) {
  const pa = String(a || '').replace(/^v/, '').split('.').map((n) => parseInt(n, 10) || 0);
  const pb = String(b || '').replace(/^v/, '').split('.').map((n) => parseInt(n, 10) || 0);
  const len = Math.max(pa.length, pb.length);
  for (let i = 0; i < len; i++) {
    const va = pa[i] || 0;
    const vb = pb[i] || 0;
    if (va !== vb) return va - vb;
  }
  return 0;
}

async function checkForWebUpdates(manual = false) {
  try {
    const res = await fetch(`../version.json?t=${Date.now()}`, { cache: 'no-store' });
    if (!res.ok) return;
    const info = await res.json();
    const remoteVer = info.pwaVersion || info.versionName;
    if (compareSemver(remoteVer, APP_VERSION) > 0) {
      showModal(`
        <h3>Update available</h3>
        <div style="color:var(--cobalt); font-weight:700; margin-bottom:8px;">QMAT Trips &middot; v${esc(remoteVer)}</div>
        <p class="muted" style="white-space:pre-line">${esc(info.releaseNotes || 'Improvements and bug fixes.')}</p>
        <p class="muted">Your trips and settings will be preserved.</p>
        <div class="row-2">
          <button class="btn-outline" id="webUpdLater">Remind me later</button>
          <button class="btn-primary" id="webUpdNow">Update &amp; reload</button>
        </div>`, () => {
        document.getElementById('webUpdLater').addEventListener('click', closeModal);
        document.getElementById('webUpdNow').addEventListener('click', async () => {
          if ('caches' in window) {
            const keys = await caches.keys();
            await Promise.all(keys.map((k) => caches.delete(k)));
          }
          if ('serviceWorker' in navigator) {
            const reg = await navigator.serviceWorker.getRegistration();
            await reg?.update().catch(() => {});
          }
          window.location.reload();
        });
      });
    } else if (manual) {
      showToast(`You're on the latest version (v${APP_VERSION}).`);
    }
  } catch (_) {
    if (manual) showToast('Could not check for updates right now.');
  }
}

// Send waiting changes as soon as the phone has a connection again.
function flushWhenBackOnline() {
  setTimeout(() => {
    if (!state.spreadsheetId || !state.session.accessToken) return;
    if (waitingOps().length) syncPending();
    else if (state.syncStatus === 'error' && Date.now() < state.session.expiresAt) refreshAllTrips();
  }, 1500);
}
window.addEventListener('online', flushWhenBackOnline);
document.addEventListener('visibilitychange', () => {
  if (document.visibilityState === 'visible' && navigator.onLine !== false && waitingOps().length && Date.now() < state.session.expiresAt) flushWhenBackOnline();
});

// --- Boot ---
loadStored();
if (DEMO) {
  // Sample data, no Google access, nothing stored. Everything below the demo branch is the normal app boot.
  import('./demo.js').then((m) => m.startDemo({
    state, render, showToast, refreshAllTrips, appVersion: APP_VERSION,
    buildExpensesTopBlock, buildExpenseSheetRow, buildSettingsRows, computeSplitAllocations,
    roundCents, defaultTabName, siblingTabName
  })).catch((err) => {
    console.error('QMAT demo failed to load', err);
    try { window.parent.postMessage({ type: 'qmat-demo-error', message: String(err && err.message || err) }, '*'); } catch (_) {}
  });
} else {
if ('serviceWorker' in navigator) {
  navigator.serviceWorker.register('./sw.js').then((reg) => reg.update().catch(() => {})).catch(() => {});
}
render();
if (clashOps().length) openConflictModal();
checkForWebUpdates(false);
if (state.session.accessToken && Date.now() < state.session.expiresAt && state.spreadsheetId) {
  refreshAllTrips();
} else if (state.session.accessToken && state.spreadsheetId) {
  state.syncStatus = 'error';
  state.syncError = 'Your Google sign-in has expired. Tap Sync now to sign in again.';
  render();
}
}
