/* Inbox Desk — triage view over Microsoft 365 mail (Microsoft Graph). */
'use strict';

const CLIENT_ID = 'f7cddbab-281a-486b-b4cc-aea0d77d29c0';
const SCOPES = ['User.Read', 'Mail.ReadWrite', 'Mail.ReadWrite.Shared', 'Mail.Send', 'MailboxSettings.ReadWrite'];
const GRAPH = 'https://graph.microsoft.com/v1.0';
const REDIRECT = location.origin + location.pathname.replace(/index\.html$/, '');

const COMPANIES = [
  { key: 'anita', name: 'Anita Goodesign', short: 'Anita', domain: 'anitagoodesign.com', color: '#E08A5A' },
  { key: 'studio', name: 'Stephen Wilson Studio', short: 'Studio', domain: 'stephenwilsonstudio.com', color: '#8FA8E0' },
  { key: 'wild', name: 'Wild Thread Studio', short: 'Wild Thread', domain: 'wildthreads.com', color: '#7FC4A4' }
];
const DEFAULT_ADDRESSES = [
  'stephen@stephenwilsonstudio.com', 'studio@stephenwilsonstudio.com',
  'stephen@wildthreads.com', 'concierge@wildthreads.com',
  'stephen@anitagoodesign.com', 'customerexperience@anitagoodesign.com'
];
const DEFAULT_PEOPLE = [
  { name: 'Taylor', email: 'taylor@stephenwilsonstudio.com' },
  { name: 'Aundrea', email: 'aundrea@stephenwilsonstudio.com' },
  { name: 'Emma', email: 'emma@anitagoodesign.com' },
  { name: 'Maren', email: 'maren@wildthreads.com' }
];
const SHOP_DOMAINS = ['amazon.com', 'amazon', 'etsy.com', 'walmart.com', 'target.com', 'ebay.com', 'costco.com', 'homedepot.com', 'lowes.com', 'wayfair.com', 'joann.com', 'michaels.com', 'hobbylobby.com', 'staples.com', 'officedepot.com', 'bestbuy.com', 'apple.com', 'nordstrom.com', 'macys.com', 'llbean.com', 'jcrew.com', 'shop.app', 'ups.com', 'fedex.com', 'usps.com'];
const ORDER_WORDS = /\b(order|shipped|shipping|delivered|delivery|receipt|invoice|confirmation|confirmed|pickup|tracking|out for delivery|refund|return)\b/i;
const FYI_SENDER = /(no-?reply|do-?not-?reply|notification|notifications|alerts?|mailer|news|updates?|digest|info@)/i;

const LANES = [
  { key: 'needs', title: 'Needs me' },
  { key: 'forward', title: 'Forward' },
  { key: 'fyi', title: 'FYI' },
  { key: 'shopping', title: 'Shopping & retailers', cls: 'shop' },
  { key: 'junk', title: 'Junk', cls: 'junk' }
];

/* ---------- storage ---------- */
const store = {
  get(k, d) { try { const v = localStorage.getItem('inboxdesk.' + k); return v ? JSON.parse(v) : d; } catch (e) { return d; } },
  set(k, v) { try { localStorage.setItem('inboxdesk.' + k, JSON.stringify(v)); } catch (e) {} }
};
let rules = store.get('rules', {});          // key: address or @domain -> {lane, to?}
let people = store.get('people', DEFAULT_PEOPLE);
let addresses = store.get('addresses', DEFAULT_ADDRESSES);

/* ---------- state ---------- */
let msal, account;
let messages = [];       // normalized inbox messages
let tracked = [];        // flagged messages (any folder)
let sources = [];        // {acct, box}: every mailbox we read
let showAllTracked = false;
let clearArmed = false;
let companyFilter = null;
let mobileLane = 'needs';
let current = null;      // message open in reader
let searchTimer = null;

/* ---------- helpers ---------- */
const $ = (id) => document.getElementById(id);
function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }
function el(html) { const t = document.createElement('template'); t.innerHTML = html.trim(); return t.content.firstElementChild; }
function toast(text, undo) {
  const t = $('toast'); t.innerHTML = esc(text) + (undo ? ' <button type="button">Undo</button>' : '');
  t.hidden = false;
  if (undo) t.querySelector('button').onclick = () => { t.hidden = true; undo(); };
  clearTimeout(toast._t); toast._t = setTimeout(() => { t.hidden = true; }, 5000);
}
function when(iso) {
  const d = new Date(iso), now = new Date();
  if (d.toDateString() === now.toDateString()) return d.toLocaleTimeString([], { hour: 'numeric', minute: '2-digit' });
  const days = (now - d) / 864e5;
  if (days < 6) return d.toLocaleDateString([], { weekday: 'short' });
  return d.toLocaleDateString([], { month: 'short', day: 'numeric' });
}
function domainOf(addr) { return (addr || '').split('@')[1] || ''; }
function companyFor(m) {
  const all = (m.recipients || []).map((a) => a.toLowerCase());
  for (const a of all) { const c = COMPANIES.find((c) => a.endsWith('@' + c.domain)); if (c && addresses.includes(a)) return c; }
  for (const a of all) { const c = COMPANIES.find((c) => a.endsWith('@' + c.domain)); if (c) return c; }
  if (m.box !== 'me') { const c = COMPANIES.find((c) => m.box.endsWith('@' + c.domain)); if (c) return c; }
  const own = ownAddr(m);
  return COMPANIES.find((c) => own.endsWith('@' + c.domain)) || COMPANIES[0];
}
function addressFor(m) {
  const all = (m.recipients || []).map((a) => a.toLowerCase());
  return all.find((a) => addresses.includes(a)) || (m.box !== 'me' ? m.box : ownAddr(m));
}
function ruleFor(m) { return rules[m.fromAddr] || rules['@' + domainOf(m.fromAddr)] || null; }
function laneFor(m) {
  const r = ruleFor(m);
  if (r) return r.lane;
  const d = domainOf(m.fromAddr);
  if (SHOP_DOMAINS.some((s) => d === s || d.endsWith('.' + s) || d.startsWith(s + '.'))) return 'shopping';
  if (m.inference === 'other' || FYI_SENDER.test(m.fromAddr)) return 'fyi';
  return 'needs';
}
function base(m) { return m.box === 'me' ? GRAPH + '/me' : GRAPH + '/users/' + encodeURIComponent(m.box); }
function mg(m, path, opts) { return graph(base(m) + path, opts, m.acct); }
function ownAddr(m) { return ((m && m.acct && m.acct.username) || (account && account.username) || '').toLowerCase(); }

/* ---------- auth + graph ---------- */
async function token(acct) {
  acct = acct || account;
  try {
    const r = await msal.acquireTokenSilent({ scopes: SCOPES, account: acct });
    return r.accessToken;
  } catch (e) {
    await msal.acquireTokenRedirect({ scopes: SCOPES, account: acct, loginHint: acct.username });
    throw e;
  }
}
async function graph(url, opts = {}, acct) {
  const t = await token(acct);
  const res = await fetch(url.startsWith('http') ? url : GRAPH + url, {
    method: opts.method || 'GET',
    headers: Object.assign({ Authorization: 'Bearer ' + t, 'Content-Type': 'application/json' }, opts.headers || {}),
    body: opts.body ? JSON.stringify(opts.body) : undefined
  });
  if (res.status === 204 || res.status === 202) return null;
  const data = await res.json().catch(() => null);
  if (!res.ok) { const err = new Error((data && data.error && data.error.message) || res.statusText); err.status = res.status; throw err; }
  return data;
}

const SELECT = 'id,subject,bodyPreview,from,toRecipients,ccRecipients,receivedDateTime,isRead,flag,categories,webLink,inferenceClassification,conversationId';
function normalize(raw, box, acct) {
  const f = raw.from && raw.from.emailAddress || {};
  return {
    id: raw.id, box, acct,
    fromName: f.name || f.address || '(unknown)', fromAddr: (f.address || '').toLowerCase(),
    subject: raw.subject || '(no subject)', preview: raw.bodyPreview || '',
    received: raw.receivedDateTime, isRead: raw.isRead,
    flag: raw.flag || {}, categories: raw.categories || [],
    webLink: raw.webLink, inference: raw.inferenceClassification,
    recipients: [].concat(raw.toRecipients || [], raw.ccRecipients || []).map((r) => (r.emailAddress && r.emailAddress.address) || '')
  };
}

async function loadAll() {
  $('summary').textContent = 'Loading your mail…';
  const accts = msal.getAllAccounts();
  sources = [];
  for (const acct of accts) {
    sources.push({ acct, box: 'me' });
    const own = (acct.username || '').toLowerCase();
    const dom = domainOf(own);
    // Other addresses on the same domain may be shared mailboxes this login can open.
    await Promise.all(addresses.filter((a) => a !== own && domainOf(a) === dom && !accts.some((x) => x.username.toLowerCase() === a)).map(async (a) => {
      try { await graph('/users/' + encodeURIComponent(a) + '/mailFolders/inbox?$select=id', {}, acct); sources.push({ acct, box: a }); } catch (e) { /* alias: arrives in the main inbox */ }
    }));
  }
  const path = (src) => src.box === 'me' ? '/me' : '/users/' + encodeURIComponent(src.box);
  const inboxLists = await Promise.all(sources.map(async (src) => {
    try {
      const d = await graph(path(src) + '/mailFolders/inbox/messages?$top=150&$orderby=receivedDateTime desc&$select=' + SELECT, {}, src.acct);
      return d.value.map((r) => normalize(r, src.box, src.acct));
    } catch (e) { return []; }
  }));
  const flaggedLists = await Promise.all(sources.map(async (src) => {
    try {
      const d = await graph(path(src) + "/messages?$top=100&$filter=flag/flagStatus eq 'flagged'&$select=" + SELECT, {}, src.acct);
      return d.value.map((r) => normalize(r, src.box, src.acct));
    } catch (e) { return []; }
  }));
  messages = inboxLists.flat().filter((m) => m.flag.flagStatus !== 'flagged');
  tracked = flaggedLists.flat();
  messages.forEach((m) => { m.company = companyFor(m); m.lane = laneFor(m); });
  tracked.forEach((m) => { m.company = companyFor(m); });
  render();
}

/* ---------- rendering ---------- */
function visible(list) { return companyFilter ? list.filter((m) => m.company.key === companyFilter) : list; }

function trackStatus(m) {
  if (m.categories.includes('Waiting')) {
    const days = Math.max(0, Math.round((Date.now() - new Date(m.received)) / 864e5));
    return { cls: 'st-wait', text: 'Waiting on them · ' + days + (days === 1 ? ' day' : ' days') };
  }
  const due = m.flag.dueDateTime && m.flag.dueDateTime.dateTime;
  if (!due) return { cls: 'st-none', text: 'No date set' };
  const d = new Date(due + (due.endsWith('Z') ? '' : 'Z'));
  const today = new Date(); today.setHours(0, 0, 0, 0);
  const dd = new Date(d); dd.setHours(0, 0, 0, 0);
  if (dd < today) return { cls: 'st-over', text: 'Overdue · reply' };
  if (dd.getTime() === today.getTime()) return { cls: 'st-due', text: 'Reply today' };
  return { cls: 'st-due', text: 'Reply by ' + d.toLocaleDateString([], { weekday: 'short', month: dd - today > 6 * 864e5 ? 'short' : undefined, day: dd - today > 6 * 864e5 ? 'numeric' : undefined }) };
}

function coLine(m) {
  return '<div class="co"><span class="dot" style="background:' + m.company.color + '"></span>' + esc(m.company.short) + '<span class="when">' + esc(when(m.received)) + '</span></div>';
}

function card(m, mode) {
  const c = el('<article class="card' + (m.isRead ? '' : ' unread') + '"></article>');
  const open = el('<button type="button" class="card-open">' + coLine(m) +
    '<span class="from">' + esc(m.fromName) + '</span><span class="subj">' + esc(m.subject) + '</span></button>');
  open.onclick = () => openReader(m);
  c.appendChild(open);
  const acts = el('<div class="card-actions"></div>');
  if (mode === 'tracking') {
    const st = trackStatus(m);
    acts.appendChild(el('<span class="status ' + st.cls + '">' + esc(st.text) + '</span>'));
    acts.appendChild(btn('Done', () => untrack(m), 'sm'));
  } else if (mode === 'forward') {
    const r = ruleFor(m); const p = r && people.find((p) => p.email === r.to);
    if (p) acts.appendChild(btn('Send to ' + p.name + ' →', () => forward(m, p), 'sm primary'));
    acts.appendChild(btn('Delete', () => del(m), 'sm danger'));
  } else {
    acts.appendChild(btn('Track', () => track(m, 2), 'sm'));
    acts.appendChild(btn('Done', () => done(m), 'sm'));
    acts.appendChild(btn('Delete', () => del(m), 'sm danger'));
    if (mode !== 'search') {
      acts.appendChild(btn('→ FYI', () => setRule(m, 'fyi'), 'sm'));
      acts.appendChild(btn('→ Shopping', () => setRule(m, 'shopping'), 'sm'));
      acts.appendChild(btn('Junk sender', () => { setRule(m, 'junk'); del(m, true); }, 'sm danger'));
    }
  }
  c.appendChild(acts);
  return c;
}
function btn(label, fn, cls) { const b = el('<button type="button" class="btn ' + (cls || '') + '">' + esc(label) + '</button>'); b.onclick = (e) => { e.stopPropagation(); fn(); }; return b; }

function render() {
  const now = new Date();
  $('today').textContent = now.toLocaleDateString([], { weekday: 'long', month: 'long', day: 'numeric' });
  const vis = visible(messages);
  const counts = {}; LANES.forEach((l) => { counts[l.key] = vis.filter((m) => m.lane === l.key).length; });
  const vt = visible(tracked);
  const overdue = vt.filter((m) => trackStatus(m).cls === 'st-over').length;
  $('summary').textContent = vis.length + ' in your inboxes · ' + counts.needs + ' need you · ' + counts.junk + ' junk · ' + vt.length + ' tracking';

  // nav
  const nav = $('nav'); nav.innerHTML = '';
  [['all', 'Everything', vis.length], ['tracking', 'Tracking', vt.length + (overdue ? ' · ' + overdue + ' overdue' : '')]].forEach(([k, label, n]) => {
    const b = el('<button type="button"' + (k === 'all' ? ' class="on"' : '') + '>' + esc(label) + ' <span' + (k === 'tracking' && overdue ? ' class="hot"' : '') + '>' + esc(n) + '</span></button>');
    b.onclick = () => { if (k === 'tracking') $('tracking').scrollIntoView({ behavior: 'smooth' }); else { companyFilter = null; render(); } };
    nav.appendChild(b);
  });

  // companies
  const cos = $('companies'); cos.innerHTML = '';
  COMPANIES.forEach((c) => {
    const box = el('<div class="company"></div>');
    const head = el('<button type="button" class="company-name' + (companyFilter === c.key ? ' on' : '') + '"><span class="dot" style="background:' + c.color + '"></span>' + esc(c.name) + '</button>');
    head.onclick = () => { companyFilter = companyFilter === c.key ? null : c.key; render(); };
    box.appendChild(head);
    addresses.filter((a) => a.endsWith('@' + c.domain)).forEach((a) => {
      const n = messages.filter((m) => !m.isRead && addressFor(m) === a).length;
      box.appendChild(el('<div class="addr"><span>' + esc(a.split('@')[0]) + '@</span><span>' + (n || '') + '</span></div>'));
    });
    cos.appendChild(box);
  });
  const acc = $('accounts'); acc.innerHTML = '';
  msal.getAllAccounts().forEach((a) => acc.appendChild(el('<div class="addr" style="padding-left:0"><span>✓ ' + esc(a.username) + '</span></div>')));
  const signedDomains = msal.getAllAccounts().map((a) => domainOf(a.username.toLowerCase()));
  const missing = COMPANIES.filter((c) => !signedDomains.includes(c.domain));
  if (missing.length) acc.appendChild(el('<div class="small" style="color:#F0A27A">Not connected: ' + esc(missing.map((c) => c.short).join(', ')) + '</div>'));

  // tracking
  const tl = $('tracking-list'); tl.innerHTML = '';
  $('tracking-count').textContent = vt.length + ' open' + (overdue ? ' · ' + overdue + ' overdue' : '');
  const order = { 'st-over': 0, 'st-due': 1, 'st-none': 2, 'st-wait': 3 };
  const sorted = vt.slice().sort((a, b) => (order[trackStatus(a).cls] - order[trackStatus(b).cls]) || (new Date(b.received) - new Date(a.received)));
  const LIMIT = window.innerWidth < 900 ? 10 : 8;
  (showAllTracked ? sorted : sorted.slice(0, LIMIT)).forEach((m) => tl.appendChild(card(m, 'tracking')));
  if (!vt.length) tl.appendChild(el('<div class="empty">Nothing tracked. Tap "Track" on any email to pin it here.</div>'));
  const tools = $('tracking-tools'); tools.innerHTML = '';
  if (sorted.length > LIMIT) tools.appendChild(btn(showAllTracked ? 'Show fewer' : 'Show all ' + sorted.length, () => { showAllTracked = !showAllTracked; render(); }, 'sm'));
  const old = vt.filter((m) => !(m.flag.dueDateTime) && (Date.now() - new Date(m.received)) > 60 * 864e5);
  if (old.length) tools.appendChild(btn(clearArmed ? 'Tap again to clear ' + old.length + ' old flags' : 'Clear ' + old.length + ' old flags (2+ months, no date)', () => {
    if (!clearArmed) { clearArmed = true; render(); setTimeout(() => { clearArmed = false; render(); }, 6000); return; }
    clearArmed = false; clearOld(old);
  }, 'sm' + (clearArmed ? ' danger' : '')));

  // tabs (phone)
  const tabs = $('tabs'); tabs.innerHTML = '';
  LANES.forEach((l) => {
    const b = el('<button type="button" role="tab"' + (mobileLane === l.key ? ' class="on"' : '') + '>' + esc(l.title.replace(' & retailers', '')) + ' ' + counts[l.key] + '</button>');
    b.onclick = () => { mobileLane = l.key; render(); };
    tabs.appendChild(b);
  });

  // lanes
  const board = $('board'); board.innerHTML = '';
  LANES.forEach((l) => {
    const lane = el('<section class="lane ' + (l.cls || '') + (mobileLane === l.key ? ' show' : '') + '"><div class="lane-head"><h2>' + esc(l.title) + '</h2><span class="muted small">' + counts[l.key] + '</span></div></section>');
    const list = vis.filter((m) => m.lane === l.key);
    if (l.key === 'shopping') renderShopping(lane, list);
    else if (l.key === 'junk') renderJunk(lane, list);
    else if (l.key === 'fyi') renderFyi(lane, list);
    else {
      const ul = el('<div class="lane-list"></div>');
      list.forEach((m) => ul.appendChild(card(m, l.key)));
      if (!list.length) ul.appendChild(el('<div class="empty">' + (l.key === 'forward' ? 'Open an email and choose "Always forward to…" to fill this.' : 'All clear.') + '</div>'));
      lane.appendChild(ul);
    }
    board.appendChild(lane);
  });
}

function rowFor(m, sub, actions) {
  const r = el('<div class="row"></div>');
  const t = el('<button type="button" class="row-text"><b>' + esc(m.fromName) + '</b><span>' + esc(sub) + '</span></button>');
  t.onclick = () => openReader(m);
  r.appendChild(t);
  actions.forEach((a) => r.appendChild(a));
  return r;
}

function renderFyi(lane, list) {
  const ul = el('<div class="lane-list"></div>');
  list.slice(0, 40).forEach((m) => ul.appendChild(rowFor(m, m.subject, [btn('Track', () => track(m, 2), 'sm'), btn('Junk', () => { setRule(m, 'junk'); del(m, true); }, 'sm danger')])));
  if (!list.length) ul.appendChild(el('<div class="empty">Nothing here.</div>'));
  lane.appendChild(ul);
  if (list.length) lane.appendChild(btn('Mark all read (' + list.filter((m) => !m.isRead).length + ')', () => markAllRead(list)));
}

function renderShopping(lane, list) {
  const orders = list.filter((m) => ORDER_WORDS.test(m.subject));
  const promos = list.filter((m) => !ORDER_WORDS.test(m.subject));
  lane.appendChild(el('<div class="lane-sub">Orders &amp; receipts</div>'));
  const o = el('<div class="lane-list"></div>');
  orders.slice(0, 20).forEach((m) => o.appendChild(rowFor(m, m.subject, [btn('Done', () => done(m), 'sm')])));
  if (!orders.length) o.appendChild(el('<div class="empty">No orders.</div>'));
  lane.appendChild(o);
  lane.appendChild(el('<div class="lane-sub">Sales &amp; promos</div>'));
  const groups = {};
  promos.forEach((m) => { (groups[m.fromAddr] = groups[m.fromAddr] || []).push(m); });
  const p = el('<div class="lane-list"></div>');
  Object.values(groups).sort((a, b) => b.length - a.length).forEach((g) => {
    p.appendChild(rowFor(g[0], g.length + (g.length === 1 ? ' email' : ' emails') + ' · ' + g[0].subject, [
      btn('Unsubscribe', () => unsubscribe(g[0]), 'sm'),
      btn('Delete', () => delMany(g), 'sm danger')
    ]));
  });
  if (!promos.length) p.appendChild(el('<div class="empty">No promos.</div>'));
  lane.appendChild(p);
}

function renderJunk(lane, list) {
  lane.appendChild(el('<p class="muted small" style="margin:0">Senders you marked as junk. New mail from them is deleted automatically.</p>'));
  const groups = {};
  list.forEach((m) => { (groups[m.fromAddr] = groups[m.fromAddr] || []).push(m); });
  const ul = el('<div class="lane-list"></div>');
  Object.values(groups).forEach((g) => {
    ul.appendChild(rowFor(g[0], g.length + (g.length === 1 ? ' email' : ' emails'), [btn('Keep', () => setRule(g[0], null), 'sm')]));
  });
  if (!list.length) ul.appendChild(el('<div class="empty">No junk waiting.</div>'));
  lane.appendChild(ul);
  if (list.length) lane.appendChild(btn('Delete all ' + list.length + ' now', () => delMany(list), 'danger'));
}

/* ---------- actions ---------- */
function removeLocal(m) { messages = messages.filter((x) => x !== m); tracked = tracked.filter((x) => x !== m); }

async function del(m, quiet) {
  removeLocal(m); render();
  try { await mg(m, '/messages/' + m.id + '/move', { method: 'POST', body: { destinationId: 'deleteditems' } }); if (!quiet) toast('Deleted'); }
  catch (e) { toast('Couldn\'t delete: ' + e.message); loadAll(); }
}
async function delMany(list) {
  list.forEach(removeLocal); render();
  let n = 0;
  for (const m of list) { try { await mg(m, '/messages/' + m.id + '/move', { method: 'POST', body: { destinationId: 'deleteditems' } }); n++; } catch (e) {} }
  toast('Deleted ' + n + ' emails');
}
async function done(m) {
  removeLocal(m); render();
  try {
    if (!m.isRead) await mg(m, '/messages/' + m.id, { method: 'PATCH', body: { isRead: true } });
    await mg(m, '/messages/' + m.id + '/move', { method: 'POST', body: { destinationId: 'archive' } });
    toast('Archived');
  } catch (e) { toast('Marked read'); }
}
async function markAllRead(list) {
  const unread = list.filter((m) => !m.isRead);
  unread.forEach((m) => { m.isRead = true; }); render();
  for (const m of unread) { try { await mg(m, '/messages/' + m.id, { method: 'PATCH', body: { isRead: true } }); } catch (e) {} }
  toast('Marked ' + unread.length + ' read');
}
function dueIn(days) {
  const d = new Date(); d.setDate(d.getDate() + days); d.setHours(17, 0, 0, 0);
  return d.toISOString().replace('Z', '');
}
async function track(m, days, waiting) {
  const body = { flag: { flagStatus: 'flagged', startDateTime: { dateTime: new Date().toISOString().replace('Z', ''), timeZone: 'UTC' } } };
  if (days != null) body.flag.dueDateTime = { dateTime: dueIn(days), timeZone: 'UTC' };
  let cats = m.categories.filter((c) => c !== 'Waiting');
  if (waiting) cats = cats.concat('Waiting');
  body.categories = cats;
  try {
    const upd = await mg(m, '/messages/' + m.id, { method: 'PATCH', body });
    const nm = normalize(upd, m.box); nm.company = m.company;
    removeLocal(m); tracked.push(nm); render();
    if (current && current.id === m.id) current = nm;
    toast(waiting ? 'Tracking — waiting on them' : 'Tracking' + (days != null ? ' — due ' + new Date(dueIn(days) + 'Z').toLocaleDateString([], { weekday: 'short' }) : ''));
  } catch (e) { toast('Couldn\'t track: ' + e.message); }
}
async function untrack(m) {
  tracked = tracked.filter((x) => x !== m); render();
  try {
    await mg(m, '/messages/' + m.id, { method: 'PATCH', body: { flag: { flagStatus: 'complete' }, categories: m.categories.filter((c) => c !== 'Waiting') } });
    toast('Marked done', async () => { await track(m, null, m.categories.includes('Waiting')); });
  } catch (e) { toast('Couldn\'t update: ' + e.message); loadAll(); }
}
async function clearOld(list) {
  tracked = tracked.filter((x) => !list.includes(x)); render();
  let n = 0;
  for (const m of list) { try { await mg(m, '/messages/' + m.id, { method: 'PATCH', body: { flag: { flagStatus: 'complete' } } }); n++; } catch (e) {} }
  toast('Cleared ' + n + ' old flags');
}
async function forward(m, p, comment) {
  try {
    await mg(m, '/messages/' + m.id + '/forward', { method: 'POST', body: { comment: comment || '', toRecipients: [{ emailAddress: { address: p.email, name: p.name } }] } });
    toast('Forwarded to ' + p.name);
    await done(m);
  } catch (e) { toast('Couldn\'t forward: ' + e.message); }
}
async function unsubscribe(m) {
  try {
    const d = await mg(m, '/messages/' + m.id + '?$select=internetMessageHeaders');
    const h = (d.internetMessageHeaders || []).find((x) => x.name.toLowerCase() === 'list-unsubscribe');
    const link = h && (h.value.match(/<(https?:[^>]+)>/) || [])[1];
    if (link) { window.open(link, '_blank', 'noopener'); toast('Opened the unsubscribe page'); }
    else toast('No unsubscribe link — use "Always junk" instead');
  } catch (e) { toast('Couldn\'t find unsubscribe link'); }
}

async function setRule(m, lane, to, scope) {
  const key = scope === 'domain' ? '@' + domainOf(m.fromAddr) : m.fromAddr;
  if (!lane) { delete rules[m.fromAddr]; delete rules['@' + domainOf(m.fromAddr)]; }
  else rules[key] = to ? { lane, to } : { lane };
  store.set('rules', rules);
  messages.forEach((x) => { x.lane = laneFor(x); });
  render();
  if (lane === 'junk') {
    try {
      await graph('/me/mailFolders/inbox/messageRules', { method: 'POST', body: {
        displayName: 'Inbox Desk junk: ' + key, sequence: 50, isEnabled: true,
        conditions: { senderContains: [key.replace(/^@/, '')] },
        actions: { delete: true, stopProcessingRules: true }
      } }, m.acct);
      toast('Future mail from ' + key + ' goes straight to Deleted');
    } catch (e) { toast('Sorted as junk here (server rule failed: ' + e.message + ')'); }
  } else toast(lane ? 'Sorted' : 'Back in Needs me');
}

/* ---------- reader ---------- */
async function openReader(m) {
  current = m;
  $('reader').hidden = false;
  $('r-company').innerHTML = '<span class="dot" style="background:' + m.company.color + '"></span>' + esc(m.company.name) + ' · ' + esc(addressFor(m));
  $('r-subject').textContent = m.subject;
  $('r-from').textContent = m.fromName + ' <' + m.fromAddr + '> · ' + new Date(m.received).toLocaleString();
  $('r-outlook').href = m.webLink || 'https://outlook.office.com/mail/';
  $('r-reply').value = '';
  const isTracked = tracked.includes(m);

  const acts = $('r-actions'); acts.innerHTML = '';
  if (isTracked) acts.appendChild(btn('Done tracking', () => { untrack(m); closeReader(); }, 'sm'));
  acts.appendChild(btn('Archive', () => { done(m); closeReader(); }, 'sm'));
  acts.appendChild(btn('Delete', () => { del(m); closeReader(); }, 'sm danger'));

  const tools = $('r-tools'); tools.innerHTML = '';
  const row = (label) => { const r = el('<div class="tool-row"><span class="lbl">' + esc(label) + '</span></div>'); tools.appendChild(r); return r; };

  const t = row('Flag to track:');
  [['Today', 0], ['Tomorrow', 1], ['Friday', (5 - new Date().getDay() + 7) % 7 || 7], ['Next week', 7], ['No date', null]].forEach(([l, d]) => t.appendChild(btn(l, () => track(m, d), 'sm')));
  t.appendChild(btn('Waiting on them', () => track(m, null, true), 'sm'));

  const r = ruleFor(m);
  const s1 = row('Always put ' + (m.fromName.split(' ')[0] || 'this sender') + ' in:');
  [['needs', 'Needs me'], ['fyi', 'FYI'], ['shopping', 'Shopping'], ['junk', 'Junk']].forEach(([lane, label]) => {
    const on = r && r.lane === lane && !r.to;
    s1.appendChild(btn((on ? '✓ ' : '') + label, () => {
      setRule(m, lane);
      if (lane === 'junk') { del(m, true); closeReader(); } else openReader(m);
    }, 'sm' + (lane === 'junk' ? ' danger' : '') + (on ? ' primary' : '')));
  });
  const dom = domainOf(m.fromAddr);
  if (dom && !/^(gmail|yahoo|outlook|hotmail|icloud|aol|me)\./.test(dom)) {
    s1.appendChild(btn('Junk all of @' + dom, () => { setRule(m, 'junk', null, 'domain'); del(m, true); closeReader(); }, 'sm danger'));
  }

  const f = row('Forward now:');
  people.forEach((p) => f.appendChild(btn(p.name, () => { forward(m, p, $('r-reply').value); closeReader(); }, 'sm')));
  const f2 = row('Always forward to:');
  people.forEach((p) => {
    const on = r && r.to === p.email;
    f2.appendChild(btn((on ? '✓ ' : '') + p.name, () => { setRule(m, 'forward', p.email); openReader(m); }, 'sm' + (on ? ' primary' : '')));
  });
  if (r) f2.appendChild(btn('Clear rule', () => { setRule(m, null); openReader(m); }, 'sm'));

  const host = $('r-body');
  const root = host.shadowRoot || host.attachShadow({ mode: 'open' });
  root.innerHTML = '<p style="font-family:sans-serif;color:#888">Loading…</p>';
  try {
    const d = await mg(m, '/messages/' + m.id + '?$select=body,bodyPreview');
    const content = (d.body && d.body.content) || '';
    let html;
    if (d.body && d.body.contentType === 'html' && content.trim()) html = cleanHtml(content);
    else html = '<pre style="white-space:pre-wrap;font-family:inherit;margin:0">' + esc(content || d.bodyPreview || '') + '</pre>';
    root.innerHTML = '<style>:host{display:block}.mail{font-family:-apple-system,Segoe UI,Inter,sans-serif;font-size:15px;line-height:1.45;color:#1C1B19;word-wrap:break-word;overflow-x:auto}.mail img{max-width:100%;height:auto}.mail table{max-width:100%}</style><div class="mail">' + html + '</div>';
    const mail = root.querySelector('.mail');
    if (!mail.textContent.trim() && !mail.querySelector('img')) mail.innerHTML = '<p>' + esc(d.bodyPreview || '(This email has no text. Use "Open in Outlook" to see it.)') + '</p>';
    if (!m.isRead) { m.isRead = true; mg(m, '/messages/' + m.id, { method: 'PATCH', body: { isRead: true } }).catch(() => {}); render(); }
  } catch (e) { root.innerHTML = '<p style="font-family:sans-serif">Couldn\'t load this email: ' + esc(e.message) + '</p>'; }
}
// Strip anything active from an email before showing it.
function cleanHtml(raw) {
  const doc = new DOMParser().parseFromString(raw, 'text/html');
  doc.querySelectorAll('script,iframe,object,embed,form,input,button,textarea,select,link,meta,base,frame,frameset,noscript').forEach((n) => n.remove());
  doc.querySelectorAll('*').forEach((n) => {
    [...n.attributes].forEach((a) => {
      const name = a.name.toLowerCase(), val = (a.value || '').trim().toLowerCase();
      if (name.startsWith('on')) n.removeAttribute(a.name);
      else if ((name === 'href' || name === 'src' || name === 'action' || name === 'formaction') && (val.startsWith('javascript:') || val.startsWith('vbscript:') || (val.startsWith('data:') && !val.startsWith('data:image/')))) n.removeAttribute(a.name);
    });
    if (n.tagName === 'A') { n.setAttribute('target', '_blank'); n.setAttribute('rel', 'noopener noreferrer'); }
  });
  const styles = [...doc.querySelectorAll('style')].map((st) => '<style>' + st.textContent.replace(/(^|\})\s*(html|body)\b/g, '$1 .mail') + '</style>').join('');
  return styles + (doc.body ? doc.body.innerHTML : '');
}
function closeReader() { $('reader').hidden = true; current = null; }

async function sendReply() {
  const m = current; const text = $('r-reply').value.trim();
  if (!m || !text) return;
  try {
    await mg(m, '/messages/' + m.id + '/reply', { method: 'POST', body: { comment: text.replace(/\n/g, '<br>') } });
    toast('Reply sent');
    $('r-reply').value = '';
  } catch (e) { toast('Couldn\'t send: ' + e.message); }
}

/* ---------- search ---------- */
async function runSearch(q) {
  const box = $('search-results');
  if (!q) { box.hidden = true; $('board').hidden = false; $('tracking').hidden = false; $('tabs').hidden = false; return; }
  $('board').hidden = true; $('tracking').hidden = true; $('tabs').hidden = true; box.hidden = false;
  box.innerHTML = '<div class="empty">Searching all mail…</div>';
  const term = '"' + q.replace(/"/g, '') + '"';
  const lists = await Promise.all(sources.map(async (src) => {
    const p = src.box === 'me' ? '/me' : '/users/' + encodeURIComponent(src.box);
    try { const d = await graph(p + '/messages?$top=40&$search=' + encodeURIComponent(term) + '&$select=' + SELECT, {}, src.acct); return d.value.map((r) => normalize(r, src.box, src.acct)); } catch (e) { return []; }
  }));
  const res = lists.flat().sort((a, b) => new Date(b.received) - new Date(a.received));
  res.forEach((m) => { m.company = companyFor(m); });
  box.innerHTML = '<div class="muted small">' + res.length + ' results for ' + esc(q) + ' across all folders</div>';
  res.forEach((m) => box.appendChild(card(m, 'search')));
}

/* ---------- settings ---------- */
function openSettings() {
  $('settings').hidden = false;
  $('s-people').value = people.map((p) => p.name + ', ' + p.email).join('\n');
  $('s-addresses').value = addresses.join('\n');
  const r = $('s-rules'); r.innerHTML = '';
  const keys = Object.keys(rules);
  if (!keys.length) r.appendChild(el('<div class="empty">No sender rules yet.</div>'));
  keys.forEach((k) => {
    const v = rules[k];
    const row = el('<div class="row"><div class="row-text"><b>' + esc(k) + '</b><span>' + esc(v.lane + (v.to ? ' → ' + v.to : '')) + '</span></div></div>');
    row.appendChild(btn('Remove', () => { delete rules[k]; store.set('rules', rules); messages.forEach((x) => { x.lane = laneFor(x); }); render(); openSettings(); }, 'sm'));
    r.appendChild(row);
  });
}
function saveSettings() {
  people = $('s-people').value.split('\n').map((l) => l.split(',').map((s) => s.trim())).filter((p) => p[0] && /@/.test(p[1] || '')).map((p) => ({ name: p[0], email: p[1].toLowerCase() }));
  addresses = $('s-addresses').value.split('\n').map((s) => s.trim().toLowerCase()).filter((s) => /@/.test(s));
  store.set('people', people); store.set('addresses', addresses);
  $('settings').hidden = true;
  loadAll();
}

/* ---------- boot ---------- */
async function boot() {
  if (!window.msal) { document.body.innerHTML = '<p style="padding:24px">Couldn\'t load the Microsoft sign-in library. Check your connection and reload.</p>'; return; }
  msal = new window.msal.PublicClientApplication({
    auth: { clientId: CLIENT_ID, authority: 'https://login.microsoftonline.com/organizations', redirectUri: REDIRECT },
    cache: { cacheLocation: 'localStorage' }
  });
  await msal.initialize();
  try {
    const r = await msal.handleRedirectPromise();
    if (r && r.account) msal.setActiveAccount(r.account);
  } catch (e) { $('signin-error').textContent = e.message; }
  account = msal.getActiveAccount() || msal.getAllAccounts()[0];
  if (!account) { $('signin').hidden = false; return; }
  msal.setActiveAccount(account);
  $('app').hidden = false;
  try { await loadAll(); } catch (e) { $('summary').textContent = 'Couldn\'t load mail: ' + e.message; }
}

$('btn-signin').onclick = () => msal.loginRedirect({ scopes: SCOPES, prompt: 'select_account' });
$('btn-signout').onclick = () => msal.logoutRedirect({ account });
$('btn-add').onclick = $('m-add').onclick = () => msal.loginRedirect({ scopes: SCOPES, prompt: 'select_account' });
$('m-settings').onclick = openSettings;
$('btn-refresh').onclick = () => loadAll();
$('btn-settings').onclick = openSettings;
$('s-close').onclick = () => { $('settings').hidden = true; };
$('s-save').onclick = saveSettings;
$('r-close').onclick = closeReader;
$('r-send').onclick = sendReply;
$('reader').onclick = (e) => { if (e.target.id === 'reader') closeReader(); };
$('search').oninput = (e) => { clearTimeout(searchTimer); const q = e.target.value.trim(); searchTimer = setTimeout(() => runSearch(q), 400); };
document.addEventListener('visibilitychange', () => { if (!document.hidden && account && Date.now() - (boot._last || 0) > 120000) { boot._last = Date.now(); loadAll().catch(() => {}); } });
boot();
