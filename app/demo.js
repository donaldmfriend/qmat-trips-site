// QMAT Trips demo mode (?demo=1)
//
// Runs the real app code against a tiny in-browser stand-in for Google Sheets and Drive,
// seeded with a sample trip. Nothing here talks to Google or touches a real Sheet:
//   - window.fetch is replaced, so only same-origin files and the fake Sheets/Drive endpoints answer;
//     every other network request is rejected.
//   - app.js skips localStorage, the service worker and the Google sign-in script in demo mode.
// Because the real code reads and writes this fake spreadsheet, the demo changes whenever the app does.

const SHEETS_HOST = 'sheets.googleapis.com';
const GOOGLE_API_HOST = 'www.googleapis.com';

// ---------------------------------------------------------------------------
// In-memory spreadsheet
// ---------------------------------------------------------------------------
const book = { nextId: 100, sheets: [] };

function addSheet(title) {
  const sheet = { id: book.nextId++, title, rows: [] };
  book.sheets.push(sheet);
  return sheet;
}
const sheetByTitle = (t) => book.sheets.find((s) => s.title === t);
const sheetById = (id) => book.sheets.find((s) => s.id === id);

function colToIdx(letters) {
  let n = 0;
  for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

// "'Trip Expenses'!A1:AZ1000", "'Trips_Index'!A:L", "'Tab'!A15" ...
function parseRange(a1) {
  const bang = a1.lastIndexOf('!');
  let tab = bang >= 0 ? a1.slice(0, bang) : '';
  const cells = bang >= 0 ? a1.slice(bang + 1) : a1;
  if (tab.startsWith("'") && tab.endsWith("'")) tab = tab.slice(1, -1).replace(/''/g, "'");
  const [from, to] = cells.split(':');
  const ref = (s) => {
    const m = /^([A-Z]+)(\d*)$/.exec(s || '');
    if (!m) throw new Error(`Unsupported range: ${a1}`);
    return { c: colToIdx(m[1]), r: m[2] ? Number(m[2]) - 1 : null };
  };
  const a = ref(from);
  const b = to ? ref(to) : a;
  return {
    tab,
    r0: a.r == null ? 0 : a.r, r1: b.r == null ? Infinity : b.r,
    c0: a.c, c1: b.c, single: !to
  };
}

const num = (v) => Number(v) || 0;
const r2 = (x) => Math.round(x * 100) / 100;

// The only formulas the app ever reads back are the per-row amounts, so evaluate those
// relative to their own row. Summary formulas at the top of a tab are never read as values.
function evalRow(raw) {
  const out = raw.map((v) => (v == null ? '' : String(v)));
  if (/^=G\d+\*I\d+$/.test(out[9] || '')) out[9] = String(Math.round(num(out[6]) * num(out[8]) * 1e8) / 1e8);
  else if ((out[9] || '').startsWith('=')) out[9] = '';
  const J = num(out[9]);
  for (let c = 12; c < out.length; c++) {
    const f = out[c];
    if (!f.startsWith('=')) continue;
    let m;
    if (/^=IF\(ISNUMBER\(\$J\d+\), ROUND\(\$J\d+, 2\), 0\)$/.test(f)) {
      out[c] = String(r2(J));
    } else if ((m = /^=IF\(ISNUMBER\(\$J\d+\), ROUND\(\$J\d+\/(\d+), 2\) \+ \(\$J\d+ - ROUND\(\$J\d+\/\d+, 2\)\*\d+\), 0\)$/.exec(f))) {
      const k = Number(m[1]);
      out[c] = String(r2(r2(J / k) + (J - r2(J / k) * k)));
    } else if ((m = /^=IF\(ISNUMBER\(\$J\d+\), ROUND\(\$J\d+\/(\d+), 2\), 0\)$/.exec(f))) {
      out[c] = String(r2(J / Number(m[1])));
    } else {
      out[c] = '';
    }
  }
  return out;
}

function readValues(rangeA1, renderOption) {
  const rg = parseRange(rangeA1);
  const sheet = sheetByTitle(rg.tab);
  if (!sheet) throw Object.assign(new Error(`Unable to parse range: ${rangeA1}`), { status: 400 });
  const last = Math.min(rg.r1, sheet.rows.length - 1);
  const rows = [];
  for (let r = rg.r0; r <= last; r++) {
    const raw = sheet.rows[r] || [];
    const row = renderOption === 'FORMULA' ? raw.map((v) => (v == null ? '' : String(v))) : evalRow(raw);
    const hi = Math.min(rg.c1, row.length - 1);
    const cells = row.slice(rg.c0, hi + 1);
    while (cells.length && cells[cells.length - 1] === '') cells.pop();
    rows.push(cells);
  }
  while (rows.length && rows[rows.length - 1].length === 0) rows.pop();
  return rows;
}

function writeValues(sheet, r0, c0, values) {
  values.forEach((row, i) => {
    const target = (sheet.rows[r0 + i] = sheet.rows[r0 + i] || []);
    row.forEach((v, j) => {
      let s = v == null ? '' : String(v);
      if (s.startsWith("'")) s = s.slice(1); // USER_ENTERED treats a leading apostrophe as "keep as text"
      target[c0 + j] = s;
    });
  });
}

function lastUsedRowInColA(sheet) {
  for (let r = sheet.rows.length - 1; r >= 0; r--) {
    if (((sheet.rows[r] || [])[0] || '') !== '') return r;
  }
  return -1;
}

function batchUpdate(requests) {
  const replies = [];
  (requests || []).forEach((req) => {
    if (req.addSheet) {
      const s = addSheet(req.addSheet.properties.title);
      replies.push({ addSheet: { properties: { sheetId: s.id, title: s.title } } });
    } else if (req.duplicateSheet) {
      const src = sheetById(req.duplicateSheet.sourceSheetId);
      const s = addSheet(req.duplicateSheet.newSheetName);
      if (src) s.rows = src.rows.map((r) => (r ? [...r] : r));
      replies.push({ duplicateSheet: { properties: { sheetId: s.id, title: s.title } } });
    } else if (req.deleteSheet) {
      book.sheets = book.sheets.filter((s) => s.id !== req.deleteSheet.sheetId);
      replies.push({});
    } else if (req.deleteDimension) {
      const { sheetId, dimension, startIndex, endIndex } = req.deleteDimension.range;
      const s = sheetById(sheetId);
      if (s && dimension === 'ROWS') s.rows.splice(startIndex, endIndex - startIndex);
      replies.push({});
    } else {
      replies.push({}); // formatting requests are cosmetic
    }
  });
  return { replies };
}

// ---------------------------------------------------------------------------
// Fake Google endpoints
// ---------------------------------------------------------------------------
const json = (obj, status = 200) =>
  new Response(JSON.stringify(obj), { status, headers: { 'Content-Type': 'application/json' } });
const googleError = (message, status = 400) => json({ error: { code: status, message } }, status);

async function bodyOf(init) {
  if (!init || typeof init.body !== 'string') return {};
  try { return JSON.parse(init.body); } catch (_) { return {}; }
}

async function handleSheets(url, init) {
  const method = (init?.method || 'GET').toUpperCase();
  const path = url.pathname.replace(/^\/v4\/spreadsheets/, '');
  try {
    if (path === '' || path === '/') {
      if (method !== 'POST') return googleError('Not supported in demo mode', 400);
      return json({ spreadsheetId: 'demo-sheet', spreadsheetUrl: '' });
    }
    if (path.endsWith(':batchUpdate')) return json(batchUpdate((await bodyOf(init)).requests));

    const vIdx = path.indexOf('/values/');
    if (vIdx >= 0) {
      let rest = path.slice(vIdx + '/values/'.length);
      let action = '';
      if (rest.endsWith(':append')) { action = 'append'; rest = rest.slice(0, -':append'.length); }
      else if (rest.endsWith(':clear')) { action = 'clear'; rest = rest.slice(0, -':clear'.length); }
      const range = decodeURIComponent(rest);
      const rg = parseRange(range);
      const sheet = sheetByTitle(rg.tab);
      if (!sheet) return googleError(`Unable to parse range: ${range}`);

      if (method === 'GET') {
        const values = readValues(range, url.searchParams.get('valueRenderOption'));
        return json({ range, majorDimension: 'ROWS', ...(values.length ? { values } : {}) });
      }
      if (action === 'clear') {
        for (let r = rg.r0; r <= Math.min(rg.r1, sheet.rows.length - 1); r++) {
          const row = sheet.rows[r];
          if (!row) continue;
          for (let c = rg.c0; c <= Math.min(rg.c1, row.length - 1); c++) row[c] = '';
        }
        return json({ clearedRange: range });
      }
      if (action === 'append') {
        const { values = [] } = await bodyOf(init);
        const at = Math.max(lastUsedRowInColA(sheet) + 1, rg.r0);
        writeValues(sheet, at, rg.c0, values);
        return json({ updates: { updatedRange: `'${sheet.title}'!A${at + 1}`, updatedRows: values.length } });
      }
      if (method === 'PUT') {
        const { values = [] } = await bodyOf(init);
        writeValues(sheet, rg.r0, rg.c0, values);
        return json({ updatedRange: range, updatedRows: values.length });
      }
    }

    // GET /{id}?fields=sheets.properties
    if (method === 'GET') {
      return json({ sheets: book.sheets.map((s) => ({ properties: { sheetId: s.id, title: s.title } })) });
    }
    return googleError('Not supported in demo mode', 400);
  } catch (err) {
    return googleError(err.message || 'Demo backend error', err.status || 400);
  }
}

let folderCounter = 1;
async function handleDrive(url, init) {
  const method = (init?.method || 'GET').toUpperCase();
  if (method === 'GET') return json({ files: [] });
  return json({ id: `demo-folder-${folderCounter++}` });
}

function installFirewall() {
  const realFetch = window.fetch.bind(window);
  window.fetch = (input, init) => {
    const url = new URL(typeof input === 'string' ? input : input.url, location.href);
    if (url.origin === location.origin) return realFetch(input, init);
    if (url.hostname === SHEETS_HOST) return handleSheets(url, init);
    if (url.hostname === GOOGLE_API_HOST && url.pathname.startsWith('/drive/v3/files')) return handleDrive(url, init);
    return Promise.reject(new TypeError('Demo mode: network access is disabled.'));
  };
}

// ---------------------------------------------------------------------------
// Sample trip
// ---------------------------------------------------------------------------
function svgScene(body, a, b) {
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 800 600" preserveAspectRatio="xMidYMid slice">` +
    `<defs><linearGradient id="g" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="${a}"/><stop offset="1" stop-color="${b}"/></linearGradient></defs>` +
    `<rect width="800" height="600" fill="url(#g)"/>${body}</svg>`;
  return `data:image/svg+xml;utf8,${encodeURIComponent(svg)}`;
}

const SCENES = {
  cliffs: svgScene(
    '<circle cx="610" cy="170" r="54" fill="#FFE2A8" opacity=".9"/><rect y="360" width="800" height="240" fill="#2F6F9F"/>' +
    '<polygon points="0,600 0,250 130,300 230,210 330,330 420,420 500,600" fill="#31483A"/><polygon points="360,600 520,380 640,430 800,300 800,600" fill="#3E5A47"/>' +
    '<polygon points="0,600 0,430 160,470 300,600" fill="#22362B"/>', '#F6B98A', '#7FB1D6'),
  levada: svgScene(
    '<polygon points="0,400 200,230 380,350 560,200 800,360 800,600 0,600" fill="#5C8F57"/><polygon points="0,500 260,330 520,430 800,320 800,600 0,600" fill="#3F7040"/>' +
    '<path d="M-20 590 C 220 470 360 520 520 430 S 760 380 840 360" stroke="#CFE3B8" stroke-width="22" fill="none" stroke-linecap="round"/>', '#B7DDF0', '#E8F4F8'),
  harbor: svgScene(
    '<rect y="340" width="800" height="260" fill="#2C6C8C"/><rect y="320" width="800" height="26" fill="#C9A77E"/>' +
    '<polygon points="140,470 300,470 270,520 170,520" fill="#F2F0EA"/><rect x="214" y="400" width="6" height="70" fill="#E9E5DB"/><polygon points="220,402 220,462 280,462" fill="#FDFCF8"/>' +
    '<polygon points="470,500 640,500 610,552 500,552" fill="#E0845B"/><rect x="552" y="426" width="6" height="74" fill="#E9E5DB"/><polygon points="558,428 558,492 622,492" fill="#FDFCF8"/>', '#FFD9A6', '#9CC7DE'),
  ridge: svgScene(
    '<circle cx="400" cy="300" r="70" fill="#FFD7A0"/><polygon points="0,600 0,360 120,330 210,390 330,300 430,380 560,290 680,370 800,330 800,600" fill="#7C5B88"/>' +
    '<polygon points="0,600 0,470 150,430 260,490 400,420 560,500 700,440 800,480 800,600" fill="#4D3A66"/><polygon points="0,600 0,540 200,520 380,570 600,530 800,560 800,600" fill="#2B2342"/>', '#F08A5D', '#5B4B8A'),
  dinner: svgScene(
    '<rect y="380" width="800" height="220" fill="#7B4B2A"/><ellipse cx="250" cy="430" rx="130" ry="40" fill="#F4E6CF"/><ellipse cx="250" cy="425" rx="96" ry="26" fill="#E1B66F"/>' +
    '<ellipse cx="540" cy="450" rx="140" ry="44" fill="#F4E6CF"/><ellipse cx="540" cy="444" rx="104" ry="29" fill="#C97B4A"/>' +
    '<rect x="380" y="300" width="36" height="110" rx="10" fill="#9C2F3C"/><rect x="392" y="270" width="12" height="38" fill="#9C2F3C"/>', '#2E2236', '#5A3A3A'),
  ferry: svgScene(
    '<rect y="330" width="800" height="270" fill="#2B6C9A"/><path d="M0 400 Q100 380 200 400 T400 400 T600 400 T800 400" stroke="#6FA7CC" stroke-width="6" fill="none"/>' +
    '<polygon points="170,350 640,350 590,430 220,430" fill="#F3F1EC"/><rect x="260" y="290" width="260" height="64" fill="#DDE6EE"/><rect x="330" y="244" width="120" height="50" fill="#F3F1EC"/>' +
    '<rect x="378" y="214" width="26" height="34" fill="#C4503C"/>', '#CFE7F6', '#8BBBDD')
};

function buildSeed(ctx) {
  const {
    buildExpensesTopBlock, buildExpenseSheetRow, buildSettingsRows, computeSplitAllocations,
    roundCents, defaultTabName, siblingTabName
  } = ctx;

  const isoDay = (offset) => {
    const d = new Date();
    d.setHours(12, 0, 0, 0);
    d.setDate(d.getDate() + offset);
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  };
  const days = [isoDay(-1), isoDay(0), isoDay(1), isoDay(2), isoDay(3)];

  const tripId = 'demo-madeira';
  const tripName = 'Madeira Crew Trip';
  const expTab = defaultTabName(tripName, 'Expenses');
  const summary = {
    tripId, tripName, destination: 'Madeira, Portugal', startDate: days[0], endDate: days[4], baseCurrency: 'USD',
    coverPhotoUrl: SCENES.cliffs, driveFolderId: 'demo-folder-0',
    expensesTabName: expTab, agendaTabName: siblingTabName(expTab, 'Agenda'),
    settingsTabName: siblingTabName(expTab, 'Settings'), photosTabName: siblingTabName(expTab, 'Photos'),
    status: 'Active'
  };
  const roster = [
    { personId: 'p_donald', displayName: 'Donald', groupType: 'Core', linkedPartnerOf: '', active: true },
    { personId: 'p_maya', displayName: 'Maya', groupType: 'Partner', linkedPartnerOf: 'p_donald', active: true },
    { personId: 'p_eric', displayName: 'Eric', groupType: 'Core', linkedPartnerOf: '', active: true },
    { personId: 'p_jeff', displayName: 'Jeff', groupType: 'Core', linkedPartnerOf: '', active: true },
    { personId: 'p_andrew', displayName: 'Andrew', groupType: 'Core', linkedPartnerOf: '', active: true }
  ];
  const everyone = roster.map((p) => p.personId);
  const nowIso = new Date().toISOString();
  const fx = [
    { effectiveTimestamp: nowIso, currencyCode: 'USD', rateToBase: 1 },
    { effectiveTimestamp: nowIso, currencyCode: 'EUR', rateToBase: 1.16 }
  ];

  const name = (id) => roster.find((p) => p.personId === id).displayName;
  const expense = (id, date, title, category, payer, amount, currency, who) => {
    const rate = currency === 'EUR' ? 1.16 : 1;
    const base = roundCents(amount * rate);
    return {
      entryId: `demo-${id}`, date, type: 'EXPENSE', title, category,
      paidByPersonId: payer, paidByName: name(payer), originalAmount: amount, currency,
      fxRateToBase: rate, baseAmount: base, splitMode: 'EQUAL', notes: '',
      allocationsByPersonId: computeSplitAllocations(base, 'EQUAL', who)
    };
  };
  const entries = [
    expense('e1', days[0], 'Funchal Airbnb (4 nights)', 'Lodging', 'p_eric', 600, 'USD', everyone),
    expense('e2', days[0], 'Airport Taxis', 'Transit', 'p_andrew', 48, 'EUR', everyone),
    expense('e3', days[1], 'Pico do Arieiro Car & Tickets', 'Activities', 'p_donald', 250, 'EUR', everyone),
    expense('e4', days[1], 'Bolo do Caco Dinner', 'Food', 'p_maya', 130, 'EUR', everyone),
    expense('e5', days[1], 'Porto Santo Ferry Tickets', 'Transit', 'p_jeff', 140, 'USD', ['p_donald', 'p_maya', 'p_eric', 'p_jeff']),
    expense('e6', days[1], 'Poncha Round', 'Drinks', 'p_jeff', 36, 'EUR', ['p_donald', 'p_maya', 'p_eric', 'p_jeff']),
    {
      entryId: 'demo-e7', date: days[1], type: 'PAYMENT', title: 'Andrew paid Eric back', category: 'Settlement',
      paidByPersonId: 'p_andrew', paidByName: 'Andrew', originalAmount: 100, currency: 'USD', fxRateToBase: 1,
      baseAmount: 100, splitMode: 'DIRECT_PAYMENT', notes: '', allocationsByPersonId: { p_eric: 100 }
    }
  ];

  const plans = [
    ['Funchal & Old Town', 'Land mid-morning, grab the rental car, check in, then wander Funchal: Mercado dos Lavradores for fruit, Zona Velha for dinner.'],
    ['Pico do Arieiro sunrise', 'Leave 4:45 AM to hit the trailhead before the crowds. PR1 ridge walk to Pico Ruivo, thermos coffee, back for a late lunch.'],
    ['25 Fontes & Santana', 'Levada do Rei to the 25 Fontes waterfall loop, then the colorful houses of Santana and a poncha stop on the north coast.'],
    ['Porto Santo day trip', 'Early ferry to Porto Santo. Beach, golden sand, long lunch, last ferry back at 6.'],
    ['Last poncha & flight home', 'Slow morning, souvenir run for bolo de mel, drop the car, evening flight.']
  ];

  const BANNERS = [SCENES.harbor, SCENES.ridge, SCENES.levada, SCENES.ferry, SCENES.cliffs];
  const photos = [
    ['demo-ph1', 'cliffs', 'Cliffs above Cabo Girão', 0], ['demo-ph2', 'ridge', 'Sunrise on the PR1 ridge', 1],
    ['demo-ph3', 'dinner', 'Bolo do caco night', 1], ['demo-ph4', 'levada', 'Levada walk to 25 Fontes', 2],
    ['demo-ph5', 'harbor', 'Funchal marina', 0], ['demo-ph6', 'ferry', 'Porto Santo ferry', 3]
  ];

  // Sheets, laid out exactly as the app writes them
  const trips = addSheet('Trips_Index');
  trips.rows = [
    ['TripID', 'TripName', 'Destination', 'StartDate', 'EndDate', 'BaseCurrency', 'CoverPhotoUrl', 'DriveFolderId',
      'ExpensesTabName', 'AgendaTabName', 'SettingsTabName', 'Status'],
    [tripId, tripName, summary.destination, days[0], days[4], 'USD', summary.coverPhotoUrl, summary.driveFolderId,
      summary.expensesTabName, summary.agendaTabName, summary.settingsTabName, 'Active']
  ];

  const settings = addSheet(summary.settingsTabName);
  writeValues(settings, 0, 0, buildSettingsRows(summary, ['USD', 'EUR'], fx, roster));

  const exp = addSheet(summary.expensesTabName);
  const top = buildExpensesTopBlock(tripName, 'USD', roster);
  writeValues(exp, 0, 0, top);
  const firstRow = top.length + 1;
  writeValues(exp, top.length, 0, entries.map((e, i) => buildExpenseSheetRow(e, roster, firstRow + i)));

  const agenda = addSheet(summary.agendaTabName);
  writeValues(agenda, 0, 0, [
    ['Date', 'DayNumber', 'DayTitle', 'DayBannerImageUrl', 'SharedPlan', ...roster.map((p) => p.displayName), 'LinksAndNotes'],
    ...days.map((d, i) => [d, String(i + 1), plans[i][0], BANNERS[i], plans[i][1], ...roster.map(() => ''),
      i === 1 ? 'AllTrails: Pico do Arieiro to Pico Ruivo (PR1)' : ''])
  ]);

  const photoSheet = addSheet(summary.photosTabName);
  writeValues(photoSheet, 0, 0, [
    ['PhotoID', 'UploadedAt', 'UploadedBy', 'DayDate', 'Caption', 'DriveFileId', 'ImageUrl', 'MimeType'],
    ...photos.map(([id, scene, caption, dayIdx], i) => [
      id, new Date(Date.now() - (photos.length - i) * 3600e3).toISOString(),
      ['Donald', 'Maya', 'Eric', 'Jeff'][i % 4], days[dayIdx], caption, `demo-file-${i}`, SCENES[scene], 'image/svg+xml'
    ])
  ]);

  return { tripId };
}

// ---------------------------------------------------------------------------
// Entry point
// ---------------------------------------------------------------------------
export async function startDemo(ctx) {
  const { state, refreshAllTrips, render, showToast, appVersion } = ctx;
  const tell = (msg) => {
    try { window.parent !== window && window.parent.postMessage(msg, '*'); } catch (_) {}
  };
  try {
    installFirewall();
    const { tripId } = buildSeed(ctx);

    state.session = { email: 'demo@qmat.trips', displayName: 'Demo', accessToken: 'demo-token', expiresAt: Date.now() + 3.15e11 };
    state.spreadsheetId = 'demo-sheet';
    state.spreadsheetUrl = 'Sample data (demo mode, nothing is saved)';
    state.selectedIdentity = 'Donald';
    state.dismissedInstallBanner = true;

    await refreshAllTrips();
    if (state.syncStatus !== 'synced' || !state.trips.length) throw new Error(state.syncError || 'Demo trip did not load.');

    state.activeTripId = tripId;
    render();
    showToast('Demo mode: sample trip, nothing is saved.');
    tell({ type: 'qmat-demo-ready', version: appVersion });
  } catch (err) {
    console.error('QMAT demo failed to start', err);
    tell({ type: 'qmat-demo-error', message: String((err && err.message) || err) });
  }
}
