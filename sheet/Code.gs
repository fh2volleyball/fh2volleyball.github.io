/**
 * DODGE STREET SPIKERS: the Google Sheet behind fh2volleyball.github.io
 *
 * Players use  /join and /gallery   (no login)
 * Admins use   /admin  (one code each, from the "Admins" tab)
 *
 * First time: choose "setup" at the top and press Run. Then Deploy > New deployment > Web app,
 * Execute as: Me, Who has access: Anyone. The full steps are in the setup guide.
 */

const FIRST_ADMINS = ['Admin 1', 'Admin 2']; // each gets a code the first time setup runs
const PLAYLIST = ''; // the part after list= in the YouTube playlist link. New videos show up in the gallery by themselves.
const PHOTO_FOLDER = 'Dodge Street Spikers photos'; // made in your Google Drive when the first photo is added
const TZ = 'Asia/Manila';
const POSITIONS = ['Setter', 'Middle', 'Open', 'Opposite', 'Libero'];
const LEVELS = ['Beginner', 'Intermediate', 'Advanced'];
const DEFAULTS = { place: '', day: 5, start: 18, end: 22, fee: 50, size: 6 };
const TABS = {
  'Next game': ['Name', 'Position', 'Level', 'Time', 'Invited by', 'Team', 'Paid'],
  'Players': ['Name', 'Position', 'Level', 'Barkada'],
  'Admins': ['Name', 'Code (6 or more letters and numbers)'],
  'Changes': ['When', 'Who', 'What changed'],
  'Data': ['The app keeps its data here. Please don’t edit this tab.', 0, 'data'],
};
const PATH = /^(club\/(settings|roster|groups)|games\/\d{4}-\d\d-\d\d|photos\/(\d{4}-\d\d-\d\d|jerseys|e\d{6,14}))$/;
const MAX_PLAYERS = 90;      // per game
const MAX_PER_PHONE = 8;     // sign-ups from one phone per game (the player plus friends)
const WRONG_LIMIT = 100;     // wrong admin codes in 10 minutes before admin pages pause

/* ------------------------------------------------------------------ */
/* Setup and the Volleyball menu                                       */
/* ------------------------------------------------------------------ */

function setup() {
  const ss = book_();
  Object.keys(TABS).forEach(tab_);
  const admins = tab_('Admins');
  if (admins.getLastRow() < 2) {
    admins.getRange(2, 1, FIRST_ADMINS.length, 2).setValues(FIRST_ADMINS.map(n => [n, newCode_()]));
  }
  const first = ss.getSheetByName('Sheet1');
  if (first && first.getLastRow() === 0) ss.deleteSheet(first);
  DriveApp.getRootFolder(); // asks for the photo permission now, not when the first photo is added
  newVideos_();
  mirror_(read_(), true);
  ss.toast('Ready. The admin codes are in the Admins tab.', 'Volleyball', 8);
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Volleyball')
    .addItem('Add an admin', 'addAdmin')
    .addItem('Repair the tabs', 'setup')
    .addToUi();
}

function addAdmin() {
  const ui = SpreadsheetApp.getUi();
  const a = ui.prompt('Add an admin', 'What is their name?', ui.ButtonSet.OK_CANCEL);
  const name = a.getResponseText().trim();
  if (a.getSelectedButton() !== ui.Button.OK || !name) return;
  const code = newCode_();
  tab_('Admins').appendRow([safe_(name), code]);
  ui.alert(name + ' is now an admin', 'Code: ' + code + '\n\nSend it to them privately. To remove them later, delete their row in the Admins tab.', ui.ButtonSet.OK);
}

/* 8 letters and numbers, without look-alikes such as O and 0. */
function newCode_() {
  const abc = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789', hex = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  let s = '';
  for (let i = 0; s.length < 8 && i + 1 < hex.length; i += 2) {
    if (i === 12 || i === 16 || i === 44 || i === 48) continue; // these places in an id are not random
    const n = parseInt(hex.substr(i, 2), 16);
    if (n < 248) s += abc[n % 31];
  }
  return s.slice(0, 4) + '-' + s.slice(4);
}

/* ------------------------------------------------------------------ */
/* The web link                                                        */
/* ------------------------------------------------------------------ */

function doGet() {
  return ContentService.createTextOutput('The volleyball sign-up is connected. Copy this page’s address into the website.');
}

function doPost(e) {
  let out;
  try {
    const q = JSON.parse(e.postData.contents);
    const f = Object.prototype.hasOwnProperty.call(ACTIONS, q.a) && ACTIONS[q.a];
    if (!f) fail_('ask', 'The page is out of date. Refresh it, then try again.');
    out = Object.assign({ ok: 1 }, f(q));
  } catch (err) {
    if (!err.club) console.error(err && err.stack || err);
    out = { ok: 0, err: err.club || 'oops', msg: err.club ? err.message : 'Something went wrong. Please try again.' };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

const ACTIONS = {
  /* ---- players, no login ---- */

  /** The next game, who's in, and the teams once an admin shows them. */
  pub: q => {
    const rev = tab_('Data').getRange(1, 2).getValue(), key = 'pub-' + rev + '-' + today_(), cache = CacheService.getScriptCache();
    let text = cache.get(key);
    if (!text) {
      text = JSON.stringify(public_(read_()));
      if (text.length < 90000) cache.put(key, text, 300);
    }
    return forPhone_(JSON.parse(text), phone_(q.dev), q.i);
  },

  /** Game days with videos or photos, events and jerseys. */
  gallery: () => {
    const cache = CacheService.getScriptCache();
    if (!cache.get('videos')) { // look for new videos about once an hour, or sooner if YouTube didn't answer
      cache.put('videos', '1', 600);
      try { if (newVideos_()) cache.put('videos', '1', 3600); } catch (err) { console.error(err); }
    }
    const key = 'gallery-' + tab_('Data').getRange(1, 2).getValue();
    let text = cache.get(key);
    if (!text) {
      text = JSON.stringify(gallery_(read_()));
      if (text.length < 90000) cache.put(key, text, 21600);
    }
    return JSON.parse(text);
  },

  /** Names that match what a player typed. Needs 2 letters, so the full list never shows. */
  find: q => {
    const t = norm_(q.q);
    if (t.replace(/ /g, '').length < 2) return { list: [] };
    const words = t.split(' '), R = roster_(read_());
    const list = Object.keys(R).map(i => ({ i: i, n: R[i].n, k: norm_(R[i].n) + ' ' + String(R[i].a || '').replace(/\|/g, ' ') }))
      .filter(p => {
        const have = p.k.split(' ');
        return words.every(w => have.some(h => h.indexOf(w) === 0)) || (t.length > 3 && alike_(t, norm_(p.n)));
      })
      .sort((a, b) => a.n.localeCompare(b.n)).slice(0, 40);
    return { list: list };
  },

  /** Join, change the time, or bring a friend. */
  join: q => locked_(() => {
    const st = read_(), g = openGame_(st, q.g), me = phone_(q.dev), R = roster_(st), list = g.in, patch = {};
    if (!me) fail_('ask', 'This browser can’t remember you. Open the link in Chrome or Safari.');
    const t = Number(q.t);
    if ([g.start - 1, g.start, g.start + 1].indexOf(t) < 0) fail_('time', 'Please choose a time.');

    let id = String(q.i || ''), name, fresh = false;
    if (q.n) {
      name = name_(q.n);
      const like = Object.keys(R).filter(i => alike_(norm_(name), norm_(R[i].n), R[i].a)).slice(0, 5).map(i => ({ i: i, n: R[i].n }));
      if (like.length && !q.sure) return { like: like };
      id = slug_(name, R, list);
      fresh = true;
      patch['club/roster'] = { p: { [id]: { n: name, pos: positions_(q.pos), l: LEVELS.indexOf(q.l) >= 0 ? q.l : 'Beginner', b: '', g: 0 } } };
    } else {
      if (!has_(R, id)) fail_('who', 'We can’t find that name anymore. Please search again.');
      name = R[id].n;
    }

    const old = has_(list, id) ? list[id] : null;
    const claim = old && old.bi && !old.cl && old.d !== me; // added by a friend, now joining from their own phone
    if (old && old.d && old.d !== me && !claim) fail_('taken', name + ' already joined from another phone. Message an admin to change it.');
    if (!old) {
      if (Object.keys(list).length >= MAX_PLAYERS) fail_('full', 'The list is full. Please message an admin.');
      if (Object.keys(list).filter(i => list[i].d === me).length >= MAX_PER_PHONE) fail_('full', 'You’ve added a lot of players from this phone. Please ask an admin to add more.');
    }

    const e = old ? { t: t, d: me } : { t: t, d: me, paid: false, at: Date.now(), n: name };
    if (claim) e.cl = 1;
    if (fresh) e.nw = true;
    if (q.by && !old) {
      const by = has_(list, q.by) ? list[q.by] : null;
      if (!by || by.d !== me) fail_('by', 'Join first, then you can add a friend.');
      e.bi = q.by;
      e.by = has_(R, q.by) ? R[q.by].n : by.n;
    }
    const said = !fresh && !q.by && details_(R[id], q);
    if (said) patch['club/roster'] = { p: { [id]: said } };
    patch['games/' + g.id] = { in: { [id]: e } };
    write_(st, patch);
    log_('Player page', !old ? (e.by ? e.by + ' added ' : '') + name + (e.by ? '' : ' joined') + ' for ' + g.date + ', ' + hour_(t) + (fresh ? ' (new player)' : '') : name + ' changed to ' + hour_(t));
    return { i: id, n: name, pub: forPhone_(public_(st), me, q.by ? q.by : id) };
  }),

  /** Can't come anymore. Only the phone that joined can do this. */
  cancel: q => locked_(() => {
    const st = read_(), g = openGame_(st, q.g), me = phone_(q.dev), id = String(q.i || ''), old = has_(g.in, id) ? g.in[id] : null;
    if (!old) return { pub: forPhone_(public_(st), me, q.me) };
    if (!me || old.d !== me) fail_('taken', 'Only the phone that joined can cancel. Please message an admin.');
    const name = roster_(st)[id] ? roster_(st)[id].n : old.n;
    write_(st, { ['games/' + g.id]: { in: { [id]: null } } });
    log_('Player page', name + ' can’t come on ' + g.date);
    return { pub: forPhone_(public_(st), me, q.me) };
  }),

  /** A player fixes their own position or level, from the phone that joined. */
  me: q => locked_(() => {
    const st = read_(), me = phone_(q.dev), id = String(q.i || ''), R = roster_(st);
    if (!has_(R, id)) fail_('who', 'We can’t find that name anymore. Please search again.');
    if (!me || !upcoming_(st).some(g => has_(g.in, id) && g.in[id].d === me)) fail_('taken', 'Join the next game first, then you can change this.');
    if (R[id].fx) fail_('fixed', 'An admin already set your position and level. Message them to change it.');
    const said = details_(R[id], q);
    if (said) {
      write_(st, { 'club/roster': { p: { [id]: said } } });
      log_('Player page', R[id].n + ' is now ' + (roster_(st)[id].pos.replace(/\//g, ', ') || 'any position') + ', ' + roster_(st)[id].l);
    }
    return { pub: forPhone_(public_(st), me, id) };
  }),

  /* ---- admins, with a code ---- */

  login: q => ({ name: admin_(q.code) }),

  /** Everything that changed since the admin page last asked. */
  load: q => {
    const name = admin_(q.code), data = tab_('Data'), rev = Number(data.getRange(1, 2).getValue()) || 0;
    if (rev === Number(q.v)) return { name: name, rev: rev, docs: {} };
    const st = read_(), docs = {};
    Object.keys(st.docs).forEach(p => { if (st.revs[p] > (Number(q.v) || 0) && p !== 'club/videos') docs[p] = st.docs[p]; });
    return { name: name, rev: st.rev, docs: docs };
  },

  /** One or more changes from an admin page. */
  save: q => {
    const name = admin_(q.code), list = q.list || {}, paths = Object.keys(list);
    if (!paths.length || !paths.every(p => PATH.test(p) && isObj_(list[p]))) fail_('ask', 'That change can’t be saved. Refresh the page, then try again.');
    return locked_(() => {
      const st = read_(), what = paths.length > 5
        ? 'Loaded a club file with ' + paths.filter(p => p.indexOf('games/') === 0).length + ' game days'
        : paths.map(p => describe_(st, p, list[p])).filter(Boolean).join('. ');
      write_(st, list);
      if (what) log_(name, what);
      return { rev: st.rev };
    });
  },

  /** One photo, already made smaller by the admin page. It goes to Google Drive, and anyone with the site can see it. */
  photo: q => {
    const name = admin_(q.code), album = albumName_(q.g);
    const bytes = Utilities.base64Decode(String(q.data || ''));
    if (bytes.length < 100 || bytes.length > 6000000 || (bytes[0] & 255) !== 255 || (bytes[1] & 255) !== 216) fail_('ask', 'That file isn’t a photo this page can use.');
    const file = photoFolder_(album).createFile(Utilities.newBlob(bytes, 'image/jpeg', album + ' ' + Utilities.formatDate(new Date(), TZ, 'HHmmss') + '.jpg'));
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    const id = file.getId();
    return locked_(() => {
      const st = read_();
      write_(st, { ['photos/' + q.g]: { p: { [id]: { w: Math.round(q.w) || 4, h: Math.round(q.h) || 3, at: Date.now(), by: name } } } });
      if (q.last) log_(name, album + ': Added ' + (q.last === 1 ? '1 photo' : q.last + ' photos'));
      return { i: id, rev: st.rev };
    });
  },

  /** Takes a photo off the gallery and moves it to the Drive trash. */
  unphoto: q => {
    const name = admin_(q.code);
    return locked_(() => {
      const st = read_(), path = 'photos/' + q.g, list = (st.docs[path] || {}).p || {};
      if (!has_(list, q.i)) return { rev: st.rev };
      try { DriveApp.getFileById(q.i).setTrashed(true); } catch (err) { console.error(err); }
      write_(st, { [path]: { p: { [q.i]: null } } });
      log_(name, (/^\d/.test(q.g) || q.g === 'jerseys' ? q.g : st.docs[path].n) + ': Removed a photo');
      return { rev: st.rev };
    });
  },
};

/* ------------------------------------------------------------------ */
/* Gallery                                                             */
/* ------------------------------------------------------------------ */

/* An album is a game day (2026-12-18), "jerseys", or an event an admin made. */
function albumName_(key) {
  key = String(key || '');
  if (key === 'jerseys') return 'Jerseys';
  if (/^\d{4}-\d\d-\d\d$/.test(key)) {
    if (key > today_()) fail_('ask', 'Photos can be added on the game day or after it.');
    return key;
  }
  const e = /^e\d{6,14}$/.test(key) && read_().docs['photos/' + key];
  if (!e || e.gone || !e.n) fail_('ask', 'That event isn’t there anymore. Refresh the page.');
  return ((e.d || '') + ' ' + e.n).trim().slice(0, 80);
}

function gallery_(st) {
  const events = [], days = {}, day = d => days[d] = days[d] || { d: d, v: [], f: [] }, other = [];
  let jerseys = [];
  const v = (st.docs['club/videos'] || {}).v || {};
  Object.keys(v).forEach(id => { if (v[id].d) day(v[id].d).v.push([id, v[id].p || 0]); else other.push([id, v[id].t || 'Video']); });
  Object.keys(st.docs).forEach(p => {
    if (p.indexOf('photos/') !== 0) return;
    const a = st.docs[p], f = a.p || {}, key = p.slice(7), list = Object.keys(f).sort((x, y) => f[x].at - f[y].at).map(i => [i, f[i].w, f[i].h]);
    if (!list.length || a.gone) return;
    if (key === 'jerseys') jerseys = list;
    else if (key[0] === 'e') events.push({ i: key, n: a.n, d: a.d || '', f: list });
    else day(key).f = list;
  });
  events.sort((a, b) => a.d < b.d ? 1 : -1);
  const list = Object.keys(days).sort().reverse().map(d => days[d]);
  list.forEach(x => x.v.sort((a, b) => a[1] - b[1]));
  return { days: list, events: events, jerseys: jerseys, other: other, yt: PLAYLIST };
}

/* Reads the newest 100 videos from the playlist page. The game day comes from the title,
   like "December 18, 2026 | Part 11". The first time, it also adds the older ones listed below.
   Returns how many videos YouTube listed. */
function newVideos_() {
  if (!PLAYLIST) return 0;
  const have = (read_().docs['club/videos'] || {}).v || {}, add = {};
  let listed = 0;
  if (!Object.keys(have).length) {
    OLD_VIDEOS.trim().split('\n').forEach(line => {
      const w = line.trim().split(' ');
      w.slice(1).forEach((id, i) => { if (id !== '-') add[id] = { d: w[0], p: i + 1 }; });
    });
  }
  try {
    const page = playlistPage_(), find = /"playlistVideoRenderer":\{"videoId":"([\w-]{11})"[\s\S]*?"title":\{"runs":\[\{"text":"((?:[^"\\]|\\.)*)"/g;
    let m;
    while ((m = find.exec(page))) {
      listed++;
      const now = videoDay_(JSON.parse('"' + m[2] + '"')), old = add[m[1]] || have[m[1]];
      if (!old) add[m[1]] = now;
      else if (now.d && (old.d !== now.d || old.p !== now.p)) add[m[1]] = { d: now.d, p: now.p, t: null }; // the title was changed
    }
  } catch (err) { console.error(err); } // YouTube not answering must never stop the page
  if (Object.keys(add).length) locked_(() => write_(read_(), { 'club/videos': { v: add } }));
  return listed;
}

/* YouTube sends one of two formats. In the phone one, quotes are written as \x22. */
function playlistPage_() {
  const t = UrlFetchApp.fetch('https://www.youtube.com/playlist?app=desktop&hl=en&list=' + PLAYLIST, { muteHttpExceptions: true, headers: { 'Accept-Language': 'en-US,en' } }).getContentText();
  if (t.indexOf('"playlistVideoRenderer"') >= 0) return t;
  return t.replace(/\\(x[0-9a-fA-F]{2}|[^x])/g, (all, c) => c.length > 1 ? String.fromCharCode(parseInt(c.slice(1), 16)) : c);
}

function videoDay_(title) {
  const months = 'jan feb mar apr may jun jul aug sep oct nov dec'.split(' ');
  const d = title.match(/([A-Za-z]{3})[a-z]*\.?\s+(\d{1,2}),?\s+(\d{4})/), p = title.match(/part\s*(\d+)/i), k = d ? months.indexOf(d[1].toLowerCase()) : -1;
  if (k < 0) return { t: title.slice(0, 100) };
  return { d: d[3] + '-' + ('0' + (k + 1)).slice(-2) + '-' + ('0' + d[2]).slice(-2), p: p ? Number(p[1]) : 0 };
}

function photoFolder_(name) {
  const props = PropertiesService.getScriptProperties();
  let top = null;
  try { top = DriveApp.getFolderById(props.getProperty('photos')); if (top.isTrashed()) top = null; } catch (err) { top = null; }
  if (!top) { top = DriveApp.createFolder(PHOTO_FOLDER); props.setProperty('photos', top.getId()); }
  const it = top.getFoldersByName(name);
  return it.hasNext() ? it.next() : top.createFolder(name);
}

/* ------------------------------------------------------------------ */
/* Who may do what                                                     */
/* ------------------------------------------------------------------ */

function admin_(code) {
  const cache = CacheService.getScriptCache(), wrong = Number(cache.get('wrong')) || 0, c = plain_(code);
  if (wrong >= WRONG_LIMIT) fail_('wait', 'Too many wrong codes were tried. Wait 10 minutes, then try again.');
  const row = c.length >= 6 && tab_('Admins').getDataRange().getDisplayValues().slice(1).filter(r => plain_(r[1]) === c)[0];
  if (!row) {
    cache.put('wrong', String(wrong + 1), 600);
    Utilities.sleep(600);
    fail_('code', 'That code doesn’t work. Check it, or ask for a new one.');
  }
  return String(row[0]).trim() || 'Admin';
}
function plain_(s) { return String(s == null ? '' : s).toUpperCase().replace(/[^A-Z0-9]/g, ''); }

/* A phone makes its own random id. Only a short fingerprint of it is stored. */
function phone_(dev) {
  dev = String(dev || '');
  if (dev.length < 16 || dev.length > 80) return '';
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, dev)).slice(0, 16);
}

function openGame_(st, id) {
  if (!/^\d{4}-\d\d-\d\d$/.test(id || '')) fail_('ask', 'Please refresh the page.');
  const g = upcoming_(st).filter(x => x.id === id)[0];
  if (!g || g.st === 'off') fail_('closed', 'There’s no sign-up for that day anymore. Please refresh the page.');
  if (g.lock) fail_('closed', 'Sign-ups are closed for this game. Please message an admin.');
  return g;
}

/* ------------------------------------------------------------------ */
/* Games                                                               */
/* ------------------------------------------------------------------ */

function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function add_(s, n) { const d = new Date(s + 'T00:00:00Z'); d.setUTCDate(d.getUTCDate() + n); return d.toISOString().slice(0, 10); }
function hour_(h) { return h === 12 ? '12NN' : (h % 12 || 12) + (h < 12 ? 'AM' : 'PM'); }

/* The same no-game days as the admin page. */
function holiday_(s) {
  const m = { '12-24': 'Christmas Eve', '12-25': 'Christmas Day', '12-31': 'New Year’s Eve', '01-01': 'New Year’s Day' }[s.slice(5)];
  if (m) return m;
  const y = +s.slice(0, 4), a = y % 19, b = y / 100 | 0, c = y % 100, d = (19 * a + b - (b / 4 | 0) - ((b - ((b + 8) / 25 | 0) + 1) / 3 | 0) + 15) % 30,
    e = (32 + 2 * (b % 4) + 2 * (c / 4 | 0) - d - c % 4) % 7, f = (a + 11 * d + 22 * e) / 451 | 0, k = d + e - 7 * f + 114;
  const easter = y + '-' + ('0' + (k / 31 | 0)).slice(-2) + '-' + ('0' + (k % 31 + 1)).slice(-2);
  return add_(easter, -2) === s ? 'Good Friday' : '';
}

function game_(st, id) {
  const s = Object.assign({}, DEFAULTS, st.docs['club/settings']), g = st.docs['games/' + id] || {}, h = holiday_(id), stt = g.st || (h ? 'off' : 'on');
  return {
    id: id, st: stt, note: g.note != null ? g.note : stt === 'off' ? h : '',
    date: stt === 'moved' && /^\d{4}-\d\d-\d\d$/.test(g.date || '') ? g.date : id,
    start: Number(stt === 'moved' && g.start || s.start), end: Number(s.end), place: s.place,
    in: g.in || {}, teams: g.teams || null, lock: !!g.lock, show: !!g.show, extra: !!g.extra,
  };
}

function upcoming_(st) {
  const s = Object.assign({}, DEFAULTS, st.docs['club/settings']), t = today_(), ids = {};
  let d = t;
  while (new Date(d + 'T00:00:00Z').getUTCDay() !== Number(s.day)) d = add_(d, 1);
  for (let i = 0; i < 8; i++) ids[add_(d, 7 * i)] = 1;
  Object.keys(st.docs).forEach(p => {
    if (p.indexOf('games/') !== 0) return;
    const id = p.slice(6), g = st.docs[p];
    if (g.extra || Object.keys(g.in || {}).length || (g.st === 'moved' && g.date >= t)) ids[id] = 1;
  });
  return Object.keys(ids).map(i => game_(st, i)).filter(g => g.date >= t).sort((a, b) => a.date < b.date ? -1 : 1);
}

function hourOf_(e, g) { const t = Number(e.t) || 0; return t >= 12 ? t : t === 7 ? g.start + 1 : g.start; }

/* The hour most of the group starts: the earliest one that at least a quarter of the players chose. */
function mainHour_(g) {
  const h = Object.keys(g.in).map(i => hourOf_(g.in[i], g)).sort((a, b) => a - b);
  const x = h.filter(v => h.filter(y => y === v).length >= h.length / 4)[0];
  return x == null ? g.start : x;
}

/* What anyone with the link may see: the next game, and other games in the same week. */
function public_(st) {
  const R = roster_(st), all = upcoming_(st), on = all.filter(g => g.st !== 'off'), next = on[0];
  const name = (i, g) => (R[i] || g.in[i] || {}).n || 'Player';
  const who = {};
  Object.keys(R).forEach(i => { who[i] = [R[i].pos || '', R[i].l || '', R[i].fx ? 1 : 0]; });
  return {
    who: who, today: today_(), size: Number(Object.assign({}, DEFAULTS, st.docs['club/settings']).size) || 6,
    off: all.filter(g => g.st === 'off' && (!next || g.date < next.date)).map(g => ({ date: g.date, note: g.note })),
    games: on.filter(g => g.date < add_(next.date, 7)).slice(0, 4).map(g => ({
      id: g.id, date: g.date, moved: g.st === 'moved', start: g.start, from: Math.min(g.start, mainHour_(g)), end: g.end, place: g.place, lock: g.lock,
      list: Object.keys(g.in).sort((a, b) => (g.in[a].at || 0) - (g.in[b].at || 0)).map(i => {
        const e = g.in[i], o = { i: i, n: name(i, g), p: (R[i] || {}).pos || '', t: hourOf_(e, g), d: e.d || '' };
        if (e.bi) o.bi = e.bi;
        return o;
      }),
      teams: g.show && g.teams ? g.teams.map(t => t.s.map(x => ({ r: x.r, i: g.in[x.id] ? x.id : '', n: g.in[x.id] ? name(x.id, g) : '' })).filter((x, k) => k < 6 || x.i)) : null,
    })),
  };
}

/* Marks the names this phone added. Nobody sees the fingerprints of other phones. */
function forPhone_(out, me, id) {
  const mine = out.who[id];
  if (mine) out.me = { i: id, pos: mine[0], l: mine[1], fx: mine[2] };
  delete out.who;
  out.games.forEach(g => g.list.forEach(p => { if (p.d && p.d === me) p.m = 1; delete p.d; }));
  return out;
}

/* ------------------------------------------------------------------ */
/* Names                                                               */
/* ------------------------------------------------------------------ */

function norm_(s) {
  return String(s == null ? '' : s).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/[^a-z0-9 ]/g, ' ').replace(/\s+/g, ' ').trim();
}
function name_(s) {
  const n = String(s).replace(/[^\p{L}\p{M}0-9 .'’\-]/gu, ' ').replace(/\s+/g, ' ').trim().replace(/^[^\p{L}]+/u, '').slice(0, 40).trim();
  if (norm_(n).length < 2) fail_('name', 'Please type your first and last name.');
  return n.split(' ').map(w => w === w.toLowerCase() || (w === w.toUpperCase() && w.length > 2) ? w[0].toUpperCase() + w.slice(1).toLowerCase() : w).join(' ');
}
function positions_(list) { return POSITIONS.filter(p => (list || []).indexOf(p) >= 0).join('/'); }
/* What a player says about themselves. Once an admin edits a player, the admin's version stays. */
function details_(p, q) {
  if (!p || p.fx || !Array.isArray(q.pos) || LEVELS.indexOf(q.l) < 0) return null;
  const pos = positions_(q.pos);
  return pos === (p.pos || '') && q.l === p.l ? null : { pos: pos, l: q.l };
}
function slug_(n, a, b) {
  const base = norm_(n).replace(/ /g, '-') || 'player';
  let id = base, k = 2;
  while (id in a || id in b) id = base + '-' + k++;
  return id;
}
/* Typing slips, where two swapped letters count as one: Jhon and John. */
function slips_(a, b) {
  const d = [];
  for (let i = 0; i <= a.length; i++) {
    d[i] = [i];
    for (let j = 1; j <= b.length; j++) {
      d[i][j] = !i ? j : Math.min(d[i - 1][j] + 1, d[i][j - 1] + 1, d[i - 1][j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
      if (i > 1 && j > 1 && a[i - 1] === b[j - 2] && a[i - 2] === b[j - 1]) d[i][j] = Math.min(d[i][j], d[i - 2][j - 2] + 1);
    }
  }
  return d[a.length][b.length];
}
function near_(a, b) {
  const m = Math.min(a.length, b.length);
  return a === b || (m > 3 && slips_(a, b) <= (m > 6 ? 2 : 1)) || (m > 2 && (a.indexOf(b) === 0 || b.indexOf(a) === 0));
}
/* Could these two be the same person? */
function alike_(a, b, other) {
  if (a === b || ('|' + (other || '') + '|').indexOf('|' + a + '|') >= 0) return true;
  const x = a.split(' '), y = b.split(' ');
  if (x.length === 1 || y.length === 1) return x.length === 1 ? y.some(w => w.length > 2 && near_(w, a)) : near_(x[0], b);
  return near_(x[0], y[0]) && near_(x[x.length - 1], y[y.length - 1]) || x.every(w => y.indexOf(w) >= 0) || y.every(w => x.indexOf(w) >= 0);
}

/* ------------------------------------------------------------------ */
/* Saving. The Data tab has one row per game day, plus one each for     */
/* the players, settings and groups. B1 counts every change.           */
/* ------------------------------------------------------------------ */

function read_() {
  const v = tab_('Data').getDataRange().getValues(), st = { rev: Number(v[0][1]) || 0, docs: {}, revs: {}, rows: {}, last: v.length };
  for (let i = 1; i < v.length; i++) {
    const p = v[i][0];
    if (!p) continue;
    st.docs[p] = JSON.parse(v[i].slice(2).map(x => String(x).slice(1)).join('') || '{}');
    st.revs[p] = Number(v[i][1]) || 0;
    st.rows[p] = i + 1;
  }
  return st;
}

function write_(st, list) {
  const sh = tab_('Data'), rev = st.rev + 1, fresh = [];
  Object.keys(list).forEach(p => {
    st.docs[p] = merge_(st.docs[p], list[p]);
    st.revs[p] = rev;
    const text = JSON.stringify(st.docs[p]), row = [p, rev];
    for (let i = 0; i < text.length; i += 45000) row.push('~' + text.substr(i, 45000)); // one cell holds up to 50,000 letters
    if (!st.rows[p]) return fresh.push(row);
    while (row.length < sh.getLastColumn()) row.push('');
    sh.getRange(st.rows[p], 1, 1, row.length).setValues([row]);
  });
  if (fresh.length) {
    const w = Math.max.apply(null, fresh.map(r => r.length));
    fresh.forEach((r, i) => { st.rows[r[0]] = st.last + 1 + i; while (r.length < w) r.push(''); });
    sh.getRange(st.last + 1, 1, fresh.length, w).setValues(fresh);
    st.last += fresh.length;
  }
  SpreadsheetApp.flush();
  sh.getRange(1, 2).setValue(rev);
  st.rev = rev;
  if (Object.keys(list).some(p => /^(games|club\/(roster|settings))/.test(p))) try { mirror_(st, 'club/roster' in list); } catch (err) { console.error(err); } // the readable tabs must never stop a sign-up
  SpreadsheetApp.flush();
}

/* Changes are merged in, so two admins and many players can save at the same time. null deletes. */
function merge_(a, b) {
  const o = Object.assign({}, a || {});
  Object.keys(b || {}).forEach(k => {
    if (k === '__proto__') return;
    if (b[k] === null) delete o[k];
    else o[k] = isObj_(b[k]) ? merge_(isObj_(o[k]) ? o[k] : {}, b[k]) : b[k];
  });
  return o;
}

function locked_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) fail_('busy', 'Many people are joining right now. Please try again.');
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ------------------------------------------------------------------ */
/* Tabs people can read                                                */
/* ------------------------------------------------------------------ */

function mirror_(st, players) {
  const R = roster_(st), g = upcoming_(st).filter(x => x.st !== 'off')[0], sh = tab_('Next game');
  const team = {};
  (g && g.teams || []).forEach((t, k) => t.s.forEach(x => { if (x.id) team[x.id] = (team[x.id] ? team[x.id] + ' and ' : '') + (k + 1); }));
  const ids = g ? Object.keys(g.in).sort((a, b) => (g.in[a].at || 0) - (g.in[b].at || 0)) : [];
  const rows = ids.map(i => {
    const e = g.in[i], p = R[i] || {};
    return [p.n || e.n || '', p.pos || 'Any', p.l || '', hour_(hourOf_(e, g)), e.by || '', team[i] || '', e.paid ? 'Yes' : ''].map(safe_);
  });
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 7).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, 7).setValues(rows);
  sh.getRange(1, 9).setValue(g ? 'Game on ' + g.date + '. This tab updates by itself, so changes typed here aren’t saved.' : 'No game yet.');

  if (!players) return;
  const pl = tab_('Players'), list = Object.keys(R).map(i => [R[i].n, R[i].pos || 'Any', R[i].l || '', R[i].b || ''].map(safe_)).sort((a, b) => a[0].localeCompare(b[0]));
  if (pl.getLastRow() > 1) pl.getRange(2, 1, pl.getLastRow() - 1, 4).clearContent();
  if (list.length) pl.getRange(2, 1, list.length, 4).setValues(list);
}

function log_(who, what) {
  try {
    const sh = tab_('Changes');
    sh.appendRow([Utilities.formatDate(new Date(), TZ, 'MMM d, h:mm a'), safe_(who), safe_(what)]);
    if (sh.getLastRow() > 3000) sh.deleteRows(2, 1000);
  } catch (err) { console.error(err); }
}

/* A short sentence for the Changes tab. */
function describe_(st, path, p) {
  const R = roster_(st), few = a => a.length > 4 ? a.length + ' players' : a.join(', ');
  if (path === 'club/settings') return 'Changed the settings';
  if (path === 'club/groups') return 'Changed who stays together';
  if (path === 'club/roster') {
    const x = p.p || {}, gone = Object.keys(x).filter(i => x[i] === null && R[i]), was = Object.keys(x).filter(i => x[i] && R[i]), nw = Object.keys(x).filter(i => x[i] && !R[i]);
    return [nw.length && 'New player: ' + few(nw.map(i => x[i].n || i)), was.length && 'Edited ' + few(was.map(i => R[i].n)), gone.length && 'Deleted ' + few(gone.map(i => R[i].n))].filter(Boolean).join('. ');
  }
  if (path.indexOf('photos/') === 0) return p.gone ? 'Removed the event ' + ((st.docs[path] || {}).n || '') : p.n ? 'Event: ' + p.n : p.gone === null ? 'Brought back an event' : '';
  const day = path.slice(6), old = (st.docs[path] || {}).in || {}, x = p.in || {}, name = i => (x[i] && x[i].n) || (R[i] || old[i] || {}).n || i, ids = Object.keys(x), out = [];
  const added = ids.filter(i => x[i] && !old[i]), gone = ids.filter(i => x[i] === null && old[i]), rest = ids.filter(i => x[i] && old[i]);
  const paid = rest.filter(i => x[i].paid === true && !old[i].paid), unpaid = rest.filter(i => x[i].paid === false && old[i].paid), time = rest.filter(i => x[i].t && x[i].t !== old[i].t);
  if (added.length) out.push('Added ' + few(added.map(name)));
  if (gone.length) out.push('Removed ' + few(gone.map(name)));
  if (paid.length) out.push('Paid: ' + few(paid.map(name)));
  if (unpaid.length) out.push('Not paid: ' + few(unpaid.map(name)));
  if (time.length) out.push('Changed the time of ' + few(time.map(name)));
  if ('teams' in p) out.push(p.teams ? 'Changed the teams' : 'Cleared the teams');
  if ('lock' in p) out.push(p.lock ? 'Locked the day' : 'Unlocked the day');
  if ('show' in p) out.push(p.show ? 'Showed the teams to players' : 'Hid the teams from players');
  if ('st' in p) out.push({ on: 'Game on', off: 'No game', moved: 'Moved the game' }[p.st] || '');
  else if ('date' in p || 'start' in p) out.push('Changed the new date or time');
  return out.filter(Boolean).length ? day + ': ' + out.filter(Boolean).join(', ') : '';
}

/* ------------------------------------------------------------------ */
/* Small helpers                                                       */
/* ------------------------------------------------------------------ */

function book_() {
  const props = PropertiesService.getScriptProperties(), ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss) { if (props.getProperty('book') !== ss.getId()) props.setProperty('book', ss.getId()); return ss; }
  return SpreadsheetApp.openById(props.getProperty('book'));
}
const TAB_MEMO = {};
function tab_(name) {
  if (TAB_MEMO[name]) return TAB_MEMO[name];
  const ss = book_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    const head = TABS[name];
    sh = ss.insertSheet(name, ss.getNumSheets());
    if (name !== 'Data') sh.getRange(1, 1, sh.getMaxRows(), head.length).setNumberFormat('@');
    else sh.getRange(1, 3, sh.getMaxRows(), 1).setNumberFormat('@');
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    sh.setFrozenRows(1);
    if (name === 'Data') sh.hideSheet(); else sh.setColumnWidths(1, head.length, name === 'Changes' ? 220 : 160);
  }
  return TAB_MEMO[name] = sh;
}
function roster_(st) { return (st.docs['club/roster'] || {}).p || {}; }
function has_(o, k) { return Object.prototype.hasOwnProperty.call(o, k); }
function isObj_(v) { return !!v && typeof v === 'object' && !Array.isArray(v); }
/* Stops a typed name from turning into a formula. */
function safe_(s) { s = String(s == null ? '' : s); return /^[=+\-@']/.test(s) ? "'" + s : s; }
function fail_(code, message) { const e = new Error(message); e.club = code; throw e; }

/* Videos that were in the playlist before the gallery: the game day, then Part 1, Part 2 and so on. */
const OLD_VIDEOS = '';
