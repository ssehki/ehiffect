/**
 * EHIFFECT BOOKING BACKEND
 * ========================
 * This one file powers three things:
 *   1. The booking website  (saves bookings, looks up clients)
 *   2. The "Bookings" sheet (your raw list of every request)
 *   3. Auto-updating tabs: "Dashboard", "Clients", "Kits", and "Denied & Rescheduled"
 *
 * SETUP (first time, or after pasting an update)
 *   1. Extensions → Apps Script → delete everything → paste this whole file → Save.
 *   2. Pick "formatSheet" in the function dropdown at the top → Run → approve permissions
 *      (it also turns on approval emails when you change a Status in the sheet).
 *   3. Deploy → Manage deployments → pencil icon → Version: New version → Deploy.
 *      (Editing the existing deployment keeps your website URL the same.)
 *   After that, a menu called "Ehiffect" appears in your sheet with a Refresh button.
 *
 * HOW YOUR SHEET WORKS
 *   • Dashboard = your daily view, kept short on purpose. Six boxes across the top (approved, pending,
 *     overdue, awaiting deposit, kits to pack, alerts) — CLICK one, or pick a list from the dropdown
 *     under them, and the "Details" list shows exactly who is in it. Click anyone in that list and
 *     their booking opens in "Open a booking": hairstyle, date and time, deals, plus ticks for deposit
 *     paid / serviced / kit packed / kit shipped, a GRAND TOTAL you can change, and a "Money received"
 *     box. Below that: "Send an email" (template + edit + tick to send), the Kits picker, and one
 *     "Revenue & charts" tick that shows or hides your revenue and all the charts. Settings are at the bottom.
 *     Warnings marked ⚠ come from checks the sheet runs for you: double-bookings, a partner who hasn't
 *     booked, a no-show client rebooking, one-time deals reused. Updates by itself.
 *   • Denied & Rescheduled = every booking that did not go ahead as booked, with what is left to do
 *     about its deposit. Their date opens up again on the website automatically.
 *   • Tick "Deposit" on a booking once you've seen the Cash App payment. Change the numbers
 *     you care about at the top (deposit amount, response hours, gap between appointments).
 *   • Clients   = one row per person: visits, deals they've used, loyalty countdown.
 *   • Kits      = every pending/approved booking's care-kit status in one place — tick "Kit
 *     packed" in the Bookings tab once you've prepped one; unpacked kits stay pinned to the
 *     top of this tab so you always know what to work on next.
 *   • Bookings  = every request. Change the Status dropdown and the other tabs refresh.
 *   • Columns are found by their header NAME, so bookings always land under the right
 *     header. ("total" may also be titled "pricing".) Columns you add yourself are left alone.
 *   • formatSheet also tidies the Bookings tab: most-used columns on the left, technical
 *     ones hidden, partner/kit details in a [+] group, phones shown as 260-298-2022, and it
 *     repairs any old rows that ended up under the wrong headers. Safe to run any time.
 *
 * NOTE: everything goes through doGet (not doPost) because browsers turn POST into GET when
 * following Apps Script's redirect, so POST from a GitHub Pages site never reliably arrives.
 */


/* ================================================================
   1. SETTINGS — the only part you'll normally want to edit
   ================================================================ */

// Every email goes out through sendMail_ below, so this is the one place to change it.
// BUSINESS_EMAIL is where new-booking / question notices arrive AND the address clients reply to.
// NOTE: Google sends mail from the account that OWNS this script. For clients to see this address as the
// sender, the sheet + script must be owned by this Google account (the dashboard line under EHIFFECT tells you
// which address emails are really coming from right now).
const BUSINESS_EMAIL = "thehiffect@gmail.com";
const NOTIFY_EMAIL = BUSINESS_EMAIL;                  // the address clients reply to
const OWNER_EMAIL = BUSINESS_EMAIL;                   // YOUR inbox: new-booking requests and other alerts for you
const REPORT_EMAIL = "ehivoltk@gmail.com";            // the weekly report goes here
const SENDER_NAME = "The Ehiffect";                   // the name clients see on your emails

// Every email goes through here. If sending fails, the reason is remembered (one note for emails to YOU, one for
// emails to clients) so the admin site can warn you instead of the failure going unnoticed. A later success clears it.
function sendMail_(opts){
  const key = String(opts.to || "").toLowerCase() === OWNER_EMAIL.toLowerCase() ? "mailErr_owner" : "mailErr_client";
  try{
    const r = MailApp.sendEmail(Object.assign({ name: SENDER_NAME, replyTo: BUSINESS_EMAIL }, opts));
    try{ const p = PropertiesService.getScriptProperties(); if(p.getProperty(key)) p.deleteProperty(key); }catch(x){}
    return r;
  }catch(e){
    try{ PropertiesService.getScriptProperties().setProperty(key, JSON.stringify({
      at: new Date().toISOString(), subject: String(opts.subject || "").slice(0, 80), msg: String((e && e.message) || e).slice(0, 240) })); }catch(x){}
    throw e;
  }
}
function mailErrors_(){
  const out = {}, p = PropertiesService.getScriptProperties();
  ["owner", "client"].forEach(k => { try{ const v = p.getProperty("mailErr_" + k); if(v) out[k] = JSON.parse(v); }catch(e){} });
  try{ out.quota = MailApp.getRemainingDailyQuota(); }catch(e){}
  return out;
}

// Which address emails are really sent from (the account that owns this script).
function senderAddress_(){
  try{ return String(Session.getEffectiveUser().getEmail() || ""); }catch(e){ return ""; }
}

// Menu item: tells you plainly where emails are coming from.
function checkEmailSender(){
  const ui = SpreadsheetApp.getUi();
  const from = senderAddress_();
  if(!from){ ui.alert("Couldn't read the sending address", "Run this again after re-authorizing the script (Apps Script editor → Run any function → Allow).", ui.ButtonSet.OK); return; }
  if(from.toLowerCase() === BUSINESS_EMAIL.toLowerCase()){
    ui.alert("Emails send from " + from + " ✓", "Emails left to send today: " + mailErrors_().quota + ".\n\nClients see " + SENDER_NAME + " <" + from + ">, and replies come back to " + BUSINESS_EMAIL + ".", ui.ButtonSet.OK);
  }else{
    ui.alert("Emails are NOT coming from " + BUSINESS_EMAIL,
      "Right now they're sent from " + from + " because that account owns this script.\n\n" +
      "Clients will see the name \"" + SENDER_NAME + "\" and replies go to " + BUSINESS_EMAIL + ", but the address underneath is still " + from + ".\n\n" +
      "To send from " + BUSINESS_EMAIL + ", the sheet has to be owned by that account (make a copy of the sheet while signed in as " + BUSINESS_EMAIL + ", then deploy from there).", ui.ButtonSet.OK);
  }
}
const PHOTO_FOLDER_NAME = "Ehiffect Booking Photos";  // Drive folder for reference photos

// GOOGLE CALENDAR: every APPROVED booking becomes a calendar event (moved if you change the date/time,
// removed if it's denied / rescheduled / cancelled). Leave CALENDAR_ID blank to use the calendar of the
// Google account that owns this sheet. To use your OTHER Google account instead, put its email here AND
// share that account's calendar with this account ("Make changes to events") — steps are in the chat.
// Denied / rescheduled / cancelled bookings are tucked away (hidden rows) in the Bookings tab and shown on the
// "Denied & Rescheduled" tab instead. Set to false to keep them visible at the bottom of Bookings.
const HIDE_MOVED_IN_BOOKINGS = true;

const CALENDAR_SYNC = true;
const CALENDAR_ID = "";   // leave blank — menu Ehiffect → "Create Ehiffect appointments calendar" sets this up for you
// The calendar actually used: CALENDAR_ID if you typed one, else the one the menu created, else the default calendar.
function calendarId_(){ return CALENDAR_ID || PropertiesService.getScriptProperties().getProperty("calendarId") || ""; }
const CALENDAR_HOURS = 4;                             // how long a styling appointment blocks on the calendar
// Phone notifications on every appointment, in minutes before it starts (Google allows up to 5).
// 1440 = 1 day, 120 = 2 hours, 60 = 1 hour. Change the numbers and every event updates on the next sync.
const CALENDAR_REMINDERS = [1440, 45, 30];
// A separate "Buffer" block right BEFORE every styling appointment (e.g. 5:55–6:10 for a 6:10 appointment),
// so you have time to set up and nothing gets booked back-to-back.
// No notifications on it. Set to 0 to turn buffers off.
const CALENDAR_BUFFER_MINUTES = 15;

// Every Nth approved visit gets flagged for a surprise loyalty gift.
const LOYALTY_SURPRISE_EVERY = 5;

// Every deal on the website: key -> name shown in your sheet.
const DEAL_NAMES = {
  btc: "Back to Campus",
  hallohair: "Hallohair",
  campuscutie: "Campus Cutie",
  loyalty: "Loyalty Love",
  flash: "Flash Deal"
};

// Deals a client should only use ONCE. If someone books with one of these again,
// the booking gets a "Deal alert" (sheet, email, and website dashboard).
// Add or remove keys from the list above to change which deals count.
const ONE_TIME_DEALS = ["btc", "hallohair"];

/* ================================================================
   LIVE SITE SETTINGS — prices, deals and weekly hours that you edit in the admin site.
   The website reads them from here (action=config) every visit; if they can't be reached it falls back to
   the defaults written in index.html, so booking never breaks.
   ================================================================ */
// Bump this when the admin site needs a newer version of this script. The admin page compares it and tells you
// plainly when your Sheet's script is out of date (instead of "unknown action").
const API_VERSION = 5;

// Every price you can edit: [id, group, label, price, regular ("was") price or 0]. These are the website's
// built-in numbers — the admin site shows them as "default" and lets you override each one.
const PRICE_CATALOG = [
  ["si.service","Sew-In","Installation only",175,0],
  ["si.synthetic","Sew-In","Synthetic hair (3 bundles)",200,0],
  ["si.synthetic.add1620","Sew-In","Synthetic hair (3 bundles) — each extra bundle, 16–20\"",25],
  ["si.synthetic.add22","Sew-In","Synthetic hair (3 bundles) — each extra bundle, 22\"+",25],
  ["si.raw.add1620","Sew-In","Raw hair package — each extra bundle, 16–20\"",0],
  ["si.raw.add22","Sew-In","Raw hair package — each extra bundle, 22\"+",0],
  ["si.human","Sew-In","Human hair package — 2 bundles",295,0],
  ["si.human.add1620","Sew-In","Human hair package — 2 bundles — each extra bundle, 16–20\"",50],
  ["si.human.add22","Sew-In","Human hair package — 2 bundles — each extra bundle, 22\"+",70],
  ["si.human3","Sew-In","Human hair package — 3 bundles",325,0],
  ["si.human3.add1620","Sew-In","Human hair package — 3 bundles — each extra bundle, 16–20\"",50],
  ["si.human3.add22","Sew-In","Human hair package — 3 bundles — each extra bundle, 22\"+",70],
  ["si.premium","Sew-In","Premium bundles",375,0],
  ["si.premium.add1620","Sew-In","Premium bundles — each extra bundle, 16–20\"",50],
  ["si.premium.add22","Sew-In","Premium bundles — each extra bundle, 22\"+",70],
  ["si.raw","Sew-In","Raw hair package",650,0],
  ["qw.service","Quick Weave","Installation only",120,0],
  ["qw.synthetic","Quick Weave","Synthetic hair (3 bundles)",160,0],
  ["qw.synthetic.add1620","Quick Weave","Synthetic hair (3 bundles) — each extra bundle, 16–20\"",25],
  ["qw.synthetic.add22","Quick Weave","Synthetic hair (3 bundles) — each extra bundle, 22\"+",25],
  ["qw.raw.add1620","Quick Weave","Raw hair package — each extra bundle, 16–20\"",0],
  ["qw.raw.add22","Quick Weave","Raw hair package — each extra bundle, 22\"+",0],
  ["qw.human","Quick Weave","Human hair package — 2 bundles",255,0],
  ["qw.human.add1620","Quick Weave","Human hair package — 2 bundles — each extra bundle, 16–20\"",50],
  ["qw.human.add22","Quick Weave","Human hair package — 2 bundles — each extra bundle, 22\"+",70],
  ["qw.human3","Quick Weave","Human hair package — 3 bundles",285,0],
  ["qw.human3.add1620","Quick Weave","Human hair package — 3 bundles — each extra bundle, 16–20\"",50],
  ["qw.human3.add22","Quick Weave","Human hair package — 3 bundles — each extra bundle, 22\"+",70],
  ["qw.premium","Quick Weave","Premium bundles",335,0],
  ["qw.premium.add1620","Quick Weave","Premium bundles — each extra bundle, 16–20\"",50],
  ["qw.premium.add22","Quick Weave","Premium bundles — each extra bundle, 22\"+",70],
  ["qw.raw","Quick Weave","Raw hair package",610,0],
  ["fulani.si","Add-ons","Fulani styling upcharge — Sew-In",80],
  ["fulani.qw","Add-ons","Fulani styling upcharge — Quick Weave",80],
  ["addon.versatile","Add-ons","Versatile styling (sew-in)",15],
  ["addon.versatile.qw","Add-ons","Versatile styling (quick weave)",15],
  ["addon.closure","Add-ons","Closure install",30],
  ["addon.extraBundleSynthetic","Add-ons","Extra bundle (synthetic)",25],
  ["braid.box.large","Braids & Twists","Box Braids — Large",180],
  ["braid.box.medium","Braids & Twists","Box Braids — Medium",200],
  ["braid.box.small","Braids & Twists","Box Braids — Small",220],
  ["braid.twist.large","Braids & Twists","Twists — Large",150],
  ["braid.twist.medium","Braids & Twists","Twists — Medium",180],
  ["braid.twist.small","Braids & Twists","Twists — Small",200],
  ["braid.twostrand.standard","Braids & Twists","Two-Strand Twists — Standard",75],
  ["braid.marley.large","Braids & Twists","Marley Twists — Large",100],
  ["braid.marley.medium","Braids & Twists","Marley Twists — Medium",140],
  ["braid.marley.small","Braids & Twists","Marley Twists — Small",180],
  ["braid.mini.shortmed","Braids & Twists","Mini Twists — Short/Medium Length",85],
  ["braid.mini.long","Braids & Twists","Mini Twists — Long Length",125],
  ["braid.mini.xlongthick","Braids & Twists","Mini Twists — Extra Long/Thick",150],
  ["braid.micro.standard","Braids & Twists","Micro Twists",500],
  ["braid.boho","Braids & Twists","Boho add-on",40],
  ["pack.braid","Braids & Twists","Hair pack (braids & twists)",20],
  ["pack.twostrand","Braids & Twists","Hair pack (two-strand)",10],
  ["pack.mini","Braids & Twists","Hair pack (mini twists)",15],
  ["cornrow.braiddown","Cornrows & Crochet","Cornrows — Braid Down",40],
  ["cornrow.6","Cornrows & Crochet","Cornrows — 6 rows",40],
  ["cornrow.8-10","Cornrows & Crochet","Cornrows — 8–10 rows",50],
  ["cornrow.custom","Cornrows & Crochet","Cornrows — Custom (starting price)",80],
  ["crochet.own","Cornrows & Crochet","Crochet — bringing own hair",75],
  ["crochet.stylist","Cornrows & Crochet","Crochet — hair provided",100],
  ["treat.massage","Treatments","Hair massage",60],
  ["treat.group2","Treatments","Group of 2 (total)",80],
  ["treat.group3","Treatments","Group of 3 (total)",100],
  ["td.thread","Takedowns","Thread & Track Removal",40],
  ["td.full","Takedowns","Full Sew-In Takedown",55],
  ["td.complete","Takedowns","Complete Takedown + Detangling",70],
  ["td.crochet","Takedowns","Crochet Takedown",50],
  ["kit.mini","Kits & fees","Mini Care Kit (add-on price)",35],
  ["kit.luxury","Kits & fees","Luxury Care Kit (upgrade price)",50],
  ["fee.squeeze","Kits & fees","Squeeze-in fee",35]
];
// The deals built into your website (the admin site can rename, re-word, pause or remove them).
const BUILTIN_DEALS = [
  { key: "btc", name: "Back to Campus", desc: "$20 off your first appointment of the semester", type: "flat", value: 20, paused: true },
  { key: "hallohair", name: "Hallohair", desc: "Free curls/crimps with any Quick Weave or Sew-In — bring a costume hair inspo for 20% off your style too (Halloween week, Oct 25–31, only)", paused: false },
  { key: "campuscutie", name: "Campus Cutie", desc: "$15 off — Wednesdays & Sundays only (ID required)", type: "flat", value: 15, paused: true },
  { key: "loyalty", name: "Loyalty Love", desc: "Your 5th install or more is 50% off", type: "percent", value: 50, paused: true },
  { key: "flash", name: "Flash Deal", desc: "A random discount announced on my IG stories — mention it and I'll confirm", paused: true }
];
const DEFAULT_HOURS = {
  0: "flex", 1: [{ start: "07:00", end: "14:00" }, { start: "18:45", end: "21:00" }], 2: [{ start: "07:00", end: "10:00" }, { start: "18:10", end: "21:00" }],
  3: [{ start: "07:00", end: "14:00" }, { start: "18:45", end: "21:00" }], 4: [{ start: "07:00", end: "10:00" }, { start: "18:10", end: "21:00" }],
  5: [{ start: "07:00", end: "12:45" }, { start: "15:00", end: "21:00" }], 6: "flex"
};
const DEAL_CATEGORIES = ["qw", "si", "braids", "cornrows", "crochet", "treatments", "takedown"];

function cfgGet_(key, fallback){
  try{ const v = PropertiesService.getScriptProperties().getProperty(key); return v ? JSON.parse(v) : fallback; }catch(e){ return fallback; }
}
function cfgSet_(key, val){ PropertiesService.getScriptProperties().setProperty(key, JSON.stringify(val)); }
function cfgNum_(v, max){ const n = Number(v); return isNaN(n) ? 0 : Math.max(0, Math.min(max || 5000, Math.round(n * 100) / 100)); }
// A usable money amount typed by a person: a real number from 0 to 5000, or null (so a typo can never save as $0).
function cfgMoney_(v){
  if(v === null || v === undefined || String(v).trim() === "") return null;
  const n = Number(String(v).replace(/[$,s]/g, ""));
  return (isNaN(n) || n < 0 || n > 5000) ? null : Math.round(n * 100) / 100;
}
function cfgDate_(v){ return /^\d{4}-\d{2}-\d{2}$/.test(String(v || "")) ? String(v) : ""; }

// The cities you work in. Bloomington is home; any date inside a trip (admin → Schedule → Where I'll be) is that trip's city.
const HOME_CITY = "Bloomington", CITIES = ["Bloomington", "Fort Wayne"];
function cityOnDate_(iso){ const t = (cfgGet_("cfg_trips", []) || []).filter(x => iso >= x.start && iso <= x.end)[0]; return t ? t.city : HOME_CITY; }
function getSiteConfig_(){
  return {
    prices: cfgGet_("cfg_prices", {}), saleEnds: cfgGet_("cfg_sale", ""), deals: cfgGet_("cfg_deals", []),
    hours: cfgGet_("cfg_hours", {}), latest: cfgGet_("cfg_latest", ""), rebookEmails: cfgGet_("cfg_rebook", true), reviewAsks: cfgGet_("cfg_reviewAsks", true),
    regulars: cfgGet_("cfg_regulars", true), regularsPasswordSet: !!regularsKey_(),
    openDay: Number(cfgGet_("cfg_openday", 0)) || 0,         // 0 = always open; 1–28 = next month's dates open on this day
    trips: cfgGet_("cfg_trips", [])                           // [{ start, end, city, added }]: when you're away from Bloomington
  };
}

// What the public website gets (no private numbers like what a deal costs you).
function publicConfig_(){
  const cache = CacheService.getScriptCache();
  const hit = cache.get("pubcfg");
  if(hit){ try{ return JSON.parse(hit); }catch(e){} }
  const c = getSiteConfig_();
  const out = { ok: true, v: API_VERSION, prices: c.prices, saleEnds: c.saleEnds, hours: c.hours, latest: c.latest,
    regularsOn: c.regulars !== false && c.regularsPasswordSet, openDay: c.openDay,
    trips: (c.trips || []).filter(t => t.end >= Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd")),   // the homepage "Regulars" link: on in admin AND a password set
    cardPay: !!square_(), cardFee: { percent: CARD_FEE_PERCENT, min: CARD_FEE_MIN },   // Square card checkout on/off, and its fee
    deals: c.deals.map(d => { const o = Object.assign({}, d); delete o.cost; delete o.oneTime; return o; }), reviews: publicReviews_(), reviewStats: reviewStats_() };
  try{ cache.put("pubcfg", JSON.stringify(out), 60); }catch(e){}
  return out;
}

function normDeal_(d){
  const key = String(d && d.key || "").replace(/[^A-Za-z0-9_]/g, "").slice(0, 40);
  if(!key) return null;
  const builtin = Object.keys(DEAL_NAMES).indexOf(key) !== -1;
  if(builtin && !d.custom){
    const o = { key: key };
    if(d.deleted === true){ o.deleted = true; return o; }
    if(d.name !== undefined) o.name = clip(d.name, 60);
    if(d.desc !== undefined) o.desc = clip(d.desc, 200);
    if(d.value !== undefined){ const v = cfgMoney_(d.value); if(v !== null) o.value = v; }
    if(d.paused !== undefined) o.paused = !!d.paused;
    return o;
  }
  if(d.deleted === true) return null;
  const type = ["flat", "percent", "charge"].indexOf(d.type) !== -1 ? d.type : "flat";
  return {
    key: key, custom: true, name: clip(d.name, 60) || "New deal", desc: clip(d.desc, 200), type: type,
    value: cfgNum_(d.value, type === "percent" ? 100 : 5000), paused: !!d.paused, oneTime: !!d.oneTime, includesKit: !!d.includesKit,
    categories: (Array.isArray(d.categories) ? d.categories : []).filter(c => DEAL_CATEGORIES.indexOf(c) !== -1),
    start: cfgDate_(d.start), end: cfgDate_(d.end), cost: cfgNum_(d.cost, 5000)
  };
}

function normHours_(h){
  const out = {};
  for(let day = 0; day <= 6; day++){
    const v = h && h[day];
    if(v === "flex" || v === "closed"){ out[day] = v; continue; }
    if(Array.isArray(v)){
      const w = v.slice(0, 3).filter(x => x && /^\d{2}:\d{2}$/.test(x.start) && /^\d{2}:\d{2}$/.test(x.end) && x.start < x.end).map(x => ({ start: x.start, end: x.end }));
      if(w.length) out[day] = w;
    }
  }
  return out;
}

// Saves whichever sections are provided (prices / sale end / deals / hours / latest time / rebooking emails).
function handleSaveConfig(body){
  const c = body.config || {};
  const known = {}; PRICE_CATALOG.forEach(r => { known[r[0]] = true; });
  if(c.prices && typeof c.prices === "object"){
    const out = {};
    Object.keys(c.prices).forEach(id => {
      if(!known[id]) return;
      const o = c.prices[id] || {}, item = {};
      const p = cfgMoney_(o.p); if(p !== null) item.p = p;
      if("w" in o){ const w = cfgMoney_(o.w); item.w = (w === null || w <= 0) ? null : w; }
      if(Object.keys(item).length) out[id] = item;
    });
    cfgSet_("cfg_prices", out);
  }
  if(c.saleEnds !== undefined) cfgSet_("cfg_sale", cfgDate_(c.saleEnds));
  if(Array.isArray(c.deals)) cfgSet_("cfg_deals", c.deals.slice(0, 15).map(normDeal_).filter(Boolean));
  if(c.hours && typeof c.hours === "object") cfgSet_("cfg_hours", normHours_(c.hours));
  if(c.latest !== undefined) cfgSet_("cfg_latest", /^\d{2}:\d{2}$/.test(String(c.latest)) ? String(c.latest) : "");
  if(c.rebookEmails !== undefined) cfgSet_("cfg_rebook", c.rebookEmails !== false);
  if(c.reviewAsks !== undefined) cfgSet_("cfg_reviewAsks", c.reviewAsks !== false);
  if(c.regulars !== undefined) cfgSet_("cfg_regulars", c.regulars !== false);
  if(c.openDay !== undefined){ const d = Math.round(Number(c.openDay)) || 0; cfgSet_("cfg_openday", d >= 1 && d <= 28 ? d : 0); }
  if(Array.isArray(c.trips)){                               // your away dates; a new trip remembers when you added it (app users get 24 hours of first dibs)
    const old = cfgGet_("cfg_trips", []);
    cfgSet_("cfg_trips", c.trips.slice(0, 30).map(t => {
      const start = cfgDate_(t && t.start), end = cfgDate_(t && t.end) || start, city = CITIES.indexOf(t && t.city) !== -1 ? t.city : "";
      if(!start || !city || end < start) return null;
      const same = old.filter(o => o.start === start && o.end === end && o.city === city)[0];
      return { start: start, end: end, city: city, added: same && same.added ? same.added : Date.now() };
    }).filter(Boolean).sort((x, y) => x.start.localeCompare(y.start)));
  }
  try{ CacheService.getScriptCache().remove("pubcfg"); }catch(e){}
  return { ok: true, config: getSiteConfig_() };
}

// Custom deals get a proper name in the sheet, and "one-time" ones are policed like Back to Campus.
function dealName_(k){
  if(DEAL_NAMES[k]) return DEAL_NAMES[k];
  const d = cfgGet_("cfg_deals", []).filter(x => x.key === k)[0];
  return d && d.name ? d.name : k;
}
function oneTimeDeals_(){
  return ONE_TIME_DEALS.concat(cfgGet_("cfg_deals", []).filter(d => d.custom && d.oneTime).map(d => d.key));
}

const VALID_STATUSES = ["pending", "approved", "denied", "rescheduled", "no-show", "cancelled"];

// Used in the ready-to-send text messages.
const CASHTAG = "$ehiixs";

// DASHBOARD PASSCODE — not written anywhere in code anymore.
// It's saved privately in this script's Script Properties (key: ADMIN_KEY), which nobody can see
// from the website or GitHub. Set or change it from the sheet: Ehiffect menu → "Set dashboard passcode".
// Without it, anyone who found your Apps Script URL could pull your client list or approve/deny
// bookings, so every admin request is checked here. No passcode set = admin is locked (fails closed).
const ADMIN_MAX_FAILS = 10;          // wrong tries allowed...
const ADMIN_LOCK_SECONDS = 900;      // ...within 15 minutes before the dashboard locks for 15 minutes
function adminKey_(){ return PropertiesService.getScriptProperties().getProperty("ADMIN_KEY") || ""; }
// Returns "ok", "unauthorized", or "locked". Counts wrong guesses so the passcode can't be brute-forced.
function checkAdmin_(given){
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get("admin_fails") || 0);
  if(fails >= ADMIN_MAX_FAILS) return "locked";
  const real = adminKey_();
  if(real && String(given || "") === real) return "ok";
  cache.put("admin_fails", String(fails + 1), ADMIN_LOCK_SECONDS);
  return "unauthorized";
}
// Menu item: set or change the dashboard passcode (stored privately in Script Properties).
function setAdminPasscode(){
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt("Set dashboard passcode", "Type a new passcode (at least 8 characters). You'll use this to log in at your site's #admin page.", ui.ButtonSet.OK_CANCEL);
  if(res.getSelectedButton() !== ui.Button.OK) return;
  const val = res.getResponseText().trim();
  if(val.length < 8){ ui.alert("Passcode not saved — it needs at least 8 characters."); return; }
  PropertiesService.getScriptProperties().setProperty("ADMIN_KEY", val);
  CacheService.getScriptCache().remove("admin_fails");
  ui.alert("Saved. Use this passcode to log in to your dashboard.");
}

// ============== Regulars' rates ==============
// Returning clients tap "Regulars" on the website and type a shared password to see and book at their previous
// (pre–Nov 5, 2026) prices. The password lives only in Script Properties and these prices are only sent to the
// site after a correct password, so neither is in the website's code. Set it from the Ehiffect menu →
// "Set regulars password". Services only: add-ons, kits and fees use today's prices, and any service not
// listed here (like the premium bundles, which didn't exist before) is today's price too.
// Keys are the same price IDs the website and admin use.
const REGULAR_PRICES = {
  "si.service": 150, "si.synthetic": 180, "si.human": 220, "si.human3": 275, "si.raw": 400,
  "qw.service": 90,  "qw.synthetic": 130, "qw.human": 220, "qw.human3": 240, "qw.raw": 400,
  "braid.twostrand.standard": 50,
  "crochet.own": 50, "crochet.stylist": 80
};
const REGULARS_MAX_FAILS = 20;       // wrong tries allowed...
const REGULARS_LOCK_SECONDS = 900;   // ...within 15 minutes before the Regulars page locks for 15 minutes
function regularsKey_(){ return PropertiesService.getScriptProperties().getProperty("REGULARS_KEY") || ""; }
// Returns "ok", "unauthorized", or "locked". No password set = locked shut (fails closed).
function checkRegulars_(given){
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get("regulars_fails") || 0);
  if(fails >= REGULARS_MAX_FAILS) return "locked";
  const real = regularsKey_();
  if(real && String(given || "").trim().toLowerCase() === real.toLowerCase()) return "ok";
  cache.put("regulars_fails", String(fails + 1), REGULARS_LOCK_SECONDS);
  return "unauthorized";
}
// Menu item: set or change the password you give your regulars (not case-sensitive).
function setRegularsPassword(){
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt("Set regulars password", "Type the password your regulars will use on the website (at least 6 characters, not case-sensitive). Changing it signs everyone out.", ui.ButtonSet.OK_CANCEL);
  if(res.getSelectedButton() !== ui.Button.OK) return;
  const val = res.getResponseText().trim();
  if(val.length < 6){ ui.alert("Password not saved — it needs at least 6 characters."); return; }
  PropertiesService.getScriptProperties().setProperty("REGULARS_KEY", val);
  CacheService.getScriptCache().remove("regulars_fails");
  ui.alert("Saved. Share this password with your regulars.");
}

// ============== Online payments (Square) ==============
// Once you approve a booking, clients can pay their deposit and the rest of their service online (never before,
// so there's nothing to refund if you can't take someone).
// Card payments go through Square and are confirmed automatically; Cash App straight to your $cashtag stays free
// and you still mark those received yourself. Turn it on from the Ehiffect menu → "Set up Square payments"
// (paste your Square access token). Nothing here does anything until you've done that.
// A card fee is added to card payments only: CARD_FEE_PERCENT of the amount, at least CARD_FEE_MIN dollars ($20 → $21).
const CARD_FEE_PERCENT = 3;
const CARD_FEE_MIN = 1;
const SQUARE_VERSION = "2026-09-16";
function cardFee_(amount){ return Math.max(CARD_FEE_MIN, Math.ceil(amount * CARD_FEE_PERCENT) / 100); }
// Square settings, or null when payments aren't set up.
function square_(){
  const p = PropertiesService.getScriptProperties();
  const token = p.getProperty("SQUARE_TOKEN") || "", loc = p.getProperty("SQUARE_LOCATION") || "";
  if(!token || !loc) return null;
  return { token: token, loc: loc, base: p.getProperty("SQUARE_SANDBOX") === "1" ? "https://connect.squareupsandbox.com" : "https://connect.squareup.com" };
}
function squareApi_(sq, method, path, payload){
  const opts = { method: method, contentType: "application/json", muteHttpExceptions: true,
    headers: { Authorization: "Bearer " + sq.token, "Square-Version": SQUARE_VERSION } };
  if(payload) opts.payload = JSON.stringify(payload);
  const res = UrlFetchApp.fetch(sq.base + path, opts);
  let j = {}; try{ j = JSON.parse(res.getContentText() || "{}"); }catch(e){}
  if(res.getResponseCode() >= 300){
    const er = (j.errors || [])[0] || {};
    throw new Error("Square: " + (er.detail || er.code || ("error " + res.getResponseCode())));
  }
  return j;
}
// What's left to pay for the service: your grand total if you set one, otherwise the booking total, minus a deposit
// that's already in. 0 for bundle orders and consultations (those are handled separately).
function balanceDue_(b){
  if(isBundle(b) || isConsult(b)) return 0;
  const total = hasGrandOverride(b) ? Number(b.grandTotal) : Number(b.total);
  if(!(total > 0)) return 0;
  return Math.max(0, Math.round((total - (isPaid(b) ? depositFor_(b) : 0)) * 100) / 100);
}
// Makes (or reuses) the Square checkout link for this booking's deposit or remaining balance. Saves it on the booking.
// kind: "deposit" or "balance". Call inside withLock.
function payLink_(b, kind){
  const sq = square_(); if(!sq) return "";
  const amount = kind === "deposit" ? depositFor_(b) : balanceDue_(b);
  if(!(amount > 0)) return "";
  const fee = cardFee_(amount), cents = Math.round((amount + fee) * 100);
  const col = kind === "deposit" ? "squareDeposit" : "squareBalance";
  const stored = String(b[col] || "").split("|");          // orderId|url|cents
  if(stored[1] && Number(stored[2]) === cents) return stored[1];
  const name = (kind === "deposit" ? (isConsult(b) ? "Consultation fee" : "Deposit") : "Rest of your service") + " · " + cleanService(b);
  const req = {
    idempotency_key: String(b.id) + "-" + kind + "-" + cents,
    order: { location_id: sq.loc, reference_id: String(b.id).slice(0, 40), line_items: [
      { name: clip(name, 200), quantity: "1", base_price_money: { amount: Math.round(amount * 100), currency: "USD" } },
      { name: "Card processing fee", quantity: "1", base_price_money: { amount: Math.round(fee * 100), currency: "USD" } } ] },
    checkout_options: { redirect_url: manageUrl(b) || SITE_URL,
      accepted_payment_methods: { apple_pay: true, google_pay: true, cash_app_pay: true, afterpay_clearpay: kind === "balance" } },
    payment_note: clip((b.name || "Client") + " · " + name, 500)
  };
  if(b.email) req.pre_populated_data = { buyer_email: String(b.email).trim() };
  const link = (squareApi_(sq, "post", "/v2/online-checkout/payment-links", req).payment_link) || {};
  if(!link.url) throw new Error("Square didn't return a checkout link.");
  const sheet = getSheet(), cm = getColumns(sheet).map;
  setCell(sheet, cm, col, b.row, [link.order_id || "", link.url, cents].join("|")); b[col] = [link.order_id || "", link.url, cents].join("|");
  ensurePayCheckTrigger_();
  return link.url;
}
// Has this Square order been paid? Asks Square about the payment itself, never trusts the "thanks" page.
function squareOrderPaid_(sq, orderId){
  if(!orderId) return false;
  const order = squareApi_(sq, "get", "/v2/orders/" + encodeURIComponent(orderId)).order || {};
  return (order.tenders || []).some(t => {
    if(!t.payment_id) return false;
    const p = squareApi_(sq, "get", "/v2/payments/" + encodeURIComponent(t.payment_id)).payment || {};
    return p.status === "COMPLETED";
  });
}
// Checks one booking's Square links and records anything newly paid. Returns true if something changed. Call inside withLock.
function syncSquarePaid_(b, sheet, cm){
  const sq = square_(); if(!sq) return false;
  let changed = false;
  const log = line => { b.paidOnline = (b.paidOnline ? b.paidOnline + "\n" : "") + line + " · " + nowStamp(); setCell(sheet, cm, "paidOnline", b.row, b.paidOnline); };
  const dep = String(b.squareDeposit || "").split("|");
  if(dep[0] && !isPaid(b) && squareOrderPaid_(sq, dep[0])){
    setCell(sheet, cm, "depositPaid", b.row, true); b.depositPaid = true;
    log((isConsult(b) ? "Consultation fee" : "Deposit") + " $" + (Number(dep[2]) / 100).toFixed(2) + " by card (Square)");
    if(!isTrue(b.depositEmailed) && emailDepositReceived(b)) setCell(sheet, cm, "depositEmailed", b.row, true);
    notifyMe("💳 Deposit paid by card: " + b.name, b.name + " (" + whenText(b) + ") paid $" + (Number(dep[2]) / 100).toFixed(2) + " by card through Square. It's marked as received.");
    changed = true;
  }
  const bal = String(b.squareBalance || "").split("|");
  if(bal[0] && !isTrue(b.balancePaid) && squareOrderPaid_(sq, bal[0])){
    setCell(sheet, cm, "balancePaid", b.row, true); b.balancePaid = true;
    log("Rest of service $" + (Number(bal[2]) / 100).toFixed(2) + " by card (Square)");
    notifyMe("💳 Paid in full online: " + b.name, b.name + " (" + whenText(b) + ") paid the rest of her service ($" + (Number(bal[2]) / 100).toFixed(2) + " incl. card fee) through Square.");
    changed = true;
  }
  return changed;
}
// Runs every 10 minutes once the first checkout link exists: picks up card payments for any booking still waiting.
function checkSquarePayments(){
  if(!square_()) return;
  let changed = false;
  withLock(() => {
    const sheet = getSheet(), cm = getColumns(sheet).map;
    readBookings().filter(b => isActive(b) && ((b.squareDeposit && !isPaid(b)) || (b.squareBalance && !isTrue(b.balancePaid))))
      .forEach(b => { try{ if(syncSquarePaid_(b, sheet, cm)) changed = true; }catch(err){ console.error("square check row " + b.row + ": " + err); } });
  });
  if(changed) refreshSoon();
}
function ensurePayCheckTrigger_(){
  try{
    if(!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === "checkSquarePayments"))
      ScriptApp.newTrigger("checkSquarePayments").timeBased().everyMinutes(10).create();
  }catch(e){}
}
// Menu item: connect your Square account (paste an access token from developer.squareup.com → your app → Credentials).
function setupSquarePayments(){
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt("Set up Square payments", "Paste your Square access token. Use the Sandbox token first if you want to test with fake cards, then come back and paste the Production one.", ui.ButtonSet.OK_CANCEL);
  if(res.getSelectedButton() !== ui.Button.OK) return;
  const token = res.getResponseText().trim();
  if(!token){ ui.alert("Nothing saved."); return; }
  const sandbox = ui.alert("Is this a Sandbox (test) token?", "Yes = test mode with fake cards. No = real payments.", ui.ButtonSet.YES_NO) === ui.Button.YES;
  const sq = { token: token, base: sandbox ? "https://connect.squareupsandbox.com" : "https://connect.squareup.com" };
  let loc = null;
  try{ loc = (squareApi_(sq, "get", "/v2/locations").locations || []).filter(l => l.status === "ACTIVE")[0]; }
  catch(err){ ui.alert("Square didn't accept that token", String(err.message || err) + "\n\nNothing was saved.", ui.ButtonSet.OK); return; }
  if(!loc){ ui.alert("No active location found in that Square account. Nothing was saved."); return; }
  const p = PropertiesService.getScriptProperties();
  p.setProperty("SQUARE_TOKEN", token); p.setProperty("SQUARE_LOCATION", loc.id); p.setProperty("SQUARE_SANDBOX", sandbox ? "1" : "");
  try{ CacheService.getScriptCache().remove("pubcfg"); }catch(e){}
  ui.alert("Square payments are on ✓", "Connected to \"" + (loc.name || loc.id) + "\"" + (sandbox ? " in TEST mode (fake cards only)." : ".") +
    "\n\nClients now see \"Pay by card\" next to Cash App for deposits and the rest of their service. Card payments mark themselves received.", ui.ButtonSet.OK);
}
// Menu item: switch online payments back off.
function turnOffSquarePayments(){
  const p = PropertiesService.getScriptProperties();
  ["SQUARE_TOKEN", "SQUARE_LOCATION", "SQUARE_SANDBOX"].forEach(k => p.deleteProperty(k));
  try{ CacheService.getScriptCache().remove("pubcfg"); }catch(e){}
  SpreadsheetApp.getUi().alert("Square payments are off. Clients only see the Cash App option now.");
}

// ============== Your address, shown only on the day ==============
// Saved privately in Script Properties (Ehiffect menu → "Set studio address"), never in the website's code.
// A client's appointment page shows it from ADDRESS_FROM_HOUR on their appointment day until that day ends, and only
// once the booking is approved and (for services) the deposit is in. After that day it's gone for good.
// Phone consultations never show it. The morning of, approved clients get a short email pointing them to it.
const ADDRESS_FROM_HOUR = 7;          // 7 AM on the appointment day
const DAYOF_EMAIL_HOUR = 7;           // the "see you today" email goes out around this hour
function studioAddress_(){
  const p = PropertiesService.getScriptProperties();
  const text = String(p.getProperty("STUDIO_ADDRESS") || "").trim();
  return text ? { text: text, notes: String(p.getProperty("STUDIO_ADDRESS_NOTES") || "").trim() } : null;
}
// Where this booking stands for seeing the address:
// "show" (today, all set), "soon" (before the day / before 7 AM), "deposit" (today but deposit not in), "past", or "" (never shown).
function addressState_(b, now){
  if(isConsult(b) || b.status !== "approved" || !studioAddress_()) return "";
  const day = parseDay(b); if(!day) return "";
  now = now || new Date();
  const opens = new Date(day.getTime() + ADDRESS_FROM_HOUR * 3600000), ends = new Date(day.getFullYear(), day.getMonth(), day.getDate() + 1);
  if(now >= ends) return "past";
  if(now < opens) return "soon";
  if(!isBundle(b) && !isPaid(b)) return "deposit";
  return "show";
}
// The address block the appointment page gets: the address itself only while it's "show".
function addressShape_(b){
  const st = addressState_(b); if(!st) return null;
  const out = { state: st, opensAt: ADDRESS_FROM_HOUR };
  if(st === "show"){ const a = studioAddress_(); out.text = a.text; out.notes = a.notes; }
  return out;
}
// Morning of: a short "see you today" email to each approved client with their deposit in (no address in the email itself).
// Runs every hour from DAYOF_EMAIL_HOUR, so a deposit marked (or a same-day booking approved) later in the day still gets it.
// Each client gets it once; nobody gets it after their appointment time has passed.
function sendDayOfEmails(){
  if(!studioAddress_()) return;
  const now = new Date();
  if(now.getHours() < DAYOF_EMAIL_HOUR) return;
  withLock(() => {
    const sheet = getSheet(), cm = getColumns(sheet).map;
    const today = new Date(); today.setHours(0, 0, 0, 0);
    readBookings().forEach(b => {
      const day = parseDay(b);
      if(!day || day.getTime() !== today.getTime() || b.status !== "approved" || isConsult(b) || !b.email) return;
      if((!isBundle(b) && !isPaid(b)) || isTrue(b.dayOfEmailed)) return;
      const startMin = parseMinutes(b);
      if(startMin !== null && startMin !== undefined && startMin + 60 < now.getHours() * 60 + now.getMinutes()) return;   // already started a while ago
      try{ if(sendTemplate(b, "dayOf")) setCell(sheet, cm, "dayOfEmailed", b.row, true); }catch(err){ console.error("day-of email row " + b.row + ": " + err); }
    });
  });
}
// Every morning (with the 9 AM prep reminder): clients whose appointment was 2–6 days ago and that you wrapped up get one
// "How did I do?" email with the anonymous feedback link. Once per booking; never for anyone you unticked the thank-you
// email for in Wrap up, consults or bundles. The 6-day cap means switching it on never emails old clients.
function sendReviewAsks_(){
  if(getSiteConfig_().reviewAsks === false) return;
  withLock(() => {
    const sheet = getSheet(), cm = getColumns(sheet).map;
    const today = new Date(); today.setHours(0, 0, 0, 0);
    let sent = 0;
    readBookings().forEach(b => {
      if(sent >= 40) return;
      if(!b.email || !isServiced(b) || isBundle(b) || isConsult(b)) return;
      if(String(b.rebookEmailed || "").trim() === "skipped" || String(b.reviewAsked || "").trim() !== "") return;
      const day = parseDay(b); if(!day) return;
      const ago = Math.round((today.getTime() - day.getTime()) / 864e5);
      if(ago < 2 || ago > 6) return;
      try{ if(sendTemplate(b, "reviewAsk")){ setCell(sheet, cm, "reviewAsked", b.row, nowStamp()); sent++; } }catch(err){ console.error("review ask row " + b.row + ": " + err); }
    });
  });
}
// Every evening: models with an approved appointment tomorrow get the "tap to confirm" email (once).
const CONFIRM_EMAIL_HOUR = 17;
function sendConfirmAsks(){
  withLock(() => {
    const sheet = getSheet(), cm = getColumns(sheet).map;
    const tomorrow = new Date(); tomorrow.setHours(0, 0, 0, 0); tomorrow.setDate(tomorrow.getDate() + 1);
    readBookings().forEach(b => {
      const day = parseDay(b);
      if(!day || day.getTime() !== tomorrow.getTime() || b.status !== "approved" || !isModel_(b) || !b.email) return;
      if(String(b.confirmedAt || "").trim() || isTrue(b.confirmEmailed)) return;
      ensureToken(b);
      try{ if(sendTemplate(b, "confirmAsk")) setCell(sheet, cm, "confirmEmailed", b.row, true); }catch(err){ console.error("confirm email row " + b.row + ": " + err); }
    });
  });
}
function ensureConfirmTrigger_(){
  try{
    if(!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === "sendConfirmAsks"))
      ScriptApp.newTrigger("sendConfirmAsks").timeBased().everyDays(1).atHour(CONFIRM_EMAIL_HOUR).create();
  }catch(e){}
}
function ensureDayOfTrigger_(){
  try{
    const p = PropertiesService.getScriptProperties(), mine = ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === "sendDayOfEmails");
    if(p.getProperty("dayOfHourly") === "1" && mine.length) return;
    mine.forEach(t => ScriptApp.deleteTrigger(t));                       // swap the old once-a-day one for an hourly one
    ScriptApp.newTrigger("sendDayOfEmails").timeBased().everyHours(1).create();
    p.setProperty("dayOfHourly", "1");
  }catch(e){}
}
// Menu item: save (or change) your address and any notes for finding you.
function setStudioAddress(){
  const ui = SpreadsheetApp.getUi(), p = PropertiesService.getScriptProperties();
  const cur = studioAddress_();
  const r1 = ui.prompt("Set studio address", "Your full address, the way clients should type it into Maps." + (cur ? "\n\nNow: " + cur.text : "") + "\n\nLeave it empty and press OK to remove it.", ui.ButtonSet.OK_CANCEL);
  if(r1.getSelectedButton() !== ui.Button.OK) return;
  const text = r1.getResponseText().trim();
  if(!text){ p.deleteProperty("STUDIO_ADDRESS"); p.deleteProperty("STUDIO_ADDRESS_NOTES"); ui.alert("Address removed. Clients won't see one."); return; }
  const r2 = ui.prompt("Anything else they should know? (optional)", "For example: which door, parking, the buzzer code, or \"text me when you're outside\".", ui.ButtonSet.OK_CANCEL);
  p.setProperty("STUDIO_ADDRESS", text.slice(0, 300));
  p.setProperty("STUDIO_ADDRESS_NOTES", r2.getSelectedButton() === ui.Button.OK ? r2.getResponseText().trim().slice(0, 500) : (cur ? cur.notes : ""));
  ensureDayOfTrigger_();
  ui.alert("Saved ✓", "Approved clients see it on their appointment page from " + ADDRESS_FROM_HOUR + " AM on their appointment day (once their deposit is in), and it disappears after that day. They also get a short \"see you today\" email that morning.", ui.ButtonSet.OK);
}

// These three are just the starting defaults — once the sheet exists, edit them from the
// "Settings" row on the Dashboard tab instead (row 9) and they'll stick; no need to touch code.
const DEPOSIT_AMOUNT = 20;               // You promise clients a reply within this many hours; older pending requests show as overdue.
const RESPONSE_HOURS = 24;
const MIN_GAP_MINUTES = 120;             // Two appointments on the same day closer together than this get a scheduling warning.

// Reads the live values (Dashboard row 9 overrides, once set) so booking creation, checks,
// texts, and the Dashboard all agree on the same numbers even if the Dashboard hasn't been open.
function getSettings(){
  const p = PropertiesService.getScriptProperties();
  const num = (key, fallback) => { const v = Number(p.getProperty(key)); return v > 0 ? v : fallback; };
  return {
    depositAmount: num("depositAmount", DEPOSIT_AMOUNT),
    responseHours: num("responseHours", RESPONSE_HOURS),
    minGapMinutes: num("minGapMinutes", MIN_GAP_MINUTES)
  };
}

function saveSetting(key, value){
  PropertiesService.getScriptProperties().setProperty(key, String(value));
}

// Bookings tab layout: formatSheet puts the columns you use most on the left and the
// technical ones on the right (hidden). Set to false to keep your own column order.
const REORDER_COLUMNS = true;
const DISPLAY_ORDER = [
  "id", "name", "phone", "ig", "email", "date", "time", "status", "depositPaid", "depositRefunded", "serviceLabel", "total", "amountPaid", "grandTotal", "dealsUsed",
  "giftKit", "careKitCost", "kitComp", "kitPacked", "shipped", "serviced", "servicedOn", "dealAlert", "checks", "notes", "contentOk", "regular", "submittedAt", "photoUrls",
  "bookingType", "partnerName", "partnerContact", "visitCount", "loyaltyFlag", "dealKeys", "approvalEmailed"
];

// Brand colors used to style the sheet.
const COLORS = {
  pink: "#B85C82", blush: "#F4E1EA", cream: "#F8F3EF", ink: "#171214", muted: "#8C7B7E",
  alertBg: "#F6D9D9", alertText: "#7A2F2F", green: "#DDEBD9", gold: "#F3E4BF", grey: "#ECE7E4"
};


/* ================================================================
   2. COLUMNS — find each column by header name (not position)
   ================================================================ */

// Every field this script reads/writes. Order only matters for a brand-new sheet;
// any field missing from your sheet is added on the far right automatically.
const HEADERS = [
  "id", "name", "phone", "ig", "email", "date", "time", "notes", "serviceLabel", "total", "status",
  "submittedAt", "photoUrls", "dealsUsed", "bookingType", "partnerName", "partnerContact",
  "giftKit", "careKitCost", "kitComp", "kitPacked", "visitCount", "loyaltyFlag", "dealKeys", "dealAlert",
  "depositPaid", "depositRefunded", "checks", "approvalEmailed", "shipped", "serviced", "servicedOn", "amountPaid", "grandTotal", "lastEmail", "emailLog", "rebookEmailed", "calendarEvent", "hairOrdered", "hairOrderedOn",
  "manageToken", "reqDate", "reqTime", "reqReason", "reqAt", "reqWithin24", "lateNote", "checkIn", "checkInPhotos", "checkInAt",
  "thread", "threadNeedsReply", "depositEmailed", "statusEmailed", "cancelInfo", "tip", "hairCost", "source", "contentOk", "regular", "regularRate",
  "squareDeposit", "squareBalance", "balancePaid", "paidOnline", "dayOfEmailed", "rescheduleCount",
  "approvedAt", "confirmedAt", "confirmEmailed", "city", "reviewAsked"
];

// Other header names that mean the same thing (ignores case, spaces, punctuation).
const HEADER_ALIASES = {
  total: ["pricing", "price"],
  serviceLabel: ["service"],
  photoUrls: ["photos"],
  dealsUsed: ["deals"]
};

function normHeader(s){ return String(s).toLowerCase().replace(/[^a-z0-9]/g, ""); }

function getSheet(){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName("Bookings");
  if(!sheet){
    sheet = ss.insertSheet("Bookings");
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

// Returns { map: field -> 0-based column index, width: columns in use }.
function getColumns(sheet){
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(normHeader);
  const map = {};
  let width = lastCol;
  HEADERS.forEach(field => {
    const names = [normHeader(field)].concat((HEADER_ALIASES[field] || []).map(normHeader));
    let idx = headers.findIndex(h => names.indexOf(h) !== -1);
    if(idx === -1){                       // missing → add it on the right, never overwrite
      width += 1;
      sheet.getRange(1, width).setValue(field);
      headers[width - 1] = normHeader(field);
      idx = width - 1;
    }
    map[field] = idx;
  });
  return { map: map, width: Math.max(width, headers.length) };
}

function colLetter(n){
  let s = "";
  while(n > 0){ const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

// Every booking as a simple object, e.g. b.name, b.status, b.dealKeys. b.row = sheet row number.
function readBookings(){
  const sheet = getSheet();
  const cols = getColumns(sheet).map;
  const data = sheet.getDataRange().getValues();
  const out = [];
  for(let i = 1; i < data.length; i++){
    const b = { row: i + 1 };
    HEADERS.forEach(f => { const v = data[i][cols[f]]; b[f] = (v === undefined ? "" : v); });
    b.status = String(b.status).trim();
    if(b.id || b.name || b.phone) out.push(b);
  }
  return out;
}

function setCell(sheet, cols, field, row, value){
  sheet.getRange(row, cols[field] + 1).setValue(value);
}


/* ================================================================
   3. CLIENTS & DEALS — who is who, and who used what
   ================================================================ */

// Same client no matter how the number was typed: "(555) 123-4567" = "5551234567".
function phoneKey(p){ return String(p).replace(/\D/g, "").slice(-10); }

// Friendly display: 2602982022 -> "260-298-2022". Anything else is left as typed.
function fmtPhone(p){
  const raw = (p === undefined || p === null) ? "" : String(p);
  let d = raw.replace(/\D/g, "");
  if(d.length === 11 && d[0] === "1") d = d.slice(1);
  return d.length === 10 ? d.slice(0, 3) + "-" + d.slice(3, 6) + "-" + d.slice(6) : raw;
}

// When a booking was made (its id is a timestamp), so "newest" stays right even after you re-sort the Bookings tab.
function bookedAt(b){
  const m = String(b.id).match(/^b_(\d{10,})/);
  if(m) return Number(m[1]);
  const t = parseSubmitted(b.submittedAt);
  return t ? t.getTime() : b.row;
}
function byNewest(a, c){ return bookedAt(c) - bookedAt(a) || c.row - a.row; }

function isActive(b){ return b.status === "pending" || b.status === "approved"; }

// Deal keys on a booking. Older bookings (before deals were tracked by key) are
// worked out from the deal names in their text.
function dealsOf(b){
  const listed = String(b.dealKeys || "").split(",").map(s => s.trim()).filter(Boolean);
  if(listed.length) return listed;
  return Object.keys(DEAL_NAMES).filter(k => String(b.dealsUsed).indexOf(DEAL_NAMES[k]) !== -1);
}

function approvedCount(all, phone, excludeRow){
  const key = phoneKey(phone);
  if(!key) return 0;
  return all.filter(b => b.row !== excludeRow && b.status === "approved" && phoneKey(b.phone) === key).length;
}

// e.g. "Back to Campus already used (approved, 09/12/2026 03:00 PM)"; empty = all clear.
function dealAlertFor(all, phone, dealKeys, excludeRow){
  const key = phoneKey(phone);
  if(!key) return "";
  const alerts = [];
  oneTimeDeals_().forEach(deal => {
    if(dealKeys.indexOf(deal) === -1) return;
    const earlier = all.filter(b => b.row !== excludeRow && phoneKey(b.phone) === key && isActive(b) && dealsOf(b).indexOf(deal) !== -1);
    if(earlier.length){
      const last = earlier[earlier.length - 1];
      alerts.push(dealName_(deal) + " already used (" + last.status + ", " + asText(last.submittedAt) + ")");
    }
  });
  return alerts.join(" · ");
}

// Client's visit number if this booking gets approved, and whether it earns a loyalty gift.
function applyApproval(sheet, cols, row){
  const all = readBookings();
  const me = all.find(b => b.row === row);
  if(!me) return null;
  const visits = approvedCount(all, me.phone, row) + 1;
  setCell(sheet, cols, "visitCount", row, visits);
  setCell(sheet, cols, "loyaltyFlag", row, visits % LOYALTY_SURPRISE_EVERY === 0);
  if(cols.approvedAt !== undefined && !String(me.approvedAt || "").trim()){ me.approvedAt = new Date().toISOString(); setCell(sheet, cols, "approvedAt", row, me.approvedAt); }
  return me;
}


/* ================================================================
   3b. SMART CHECKS — the sheet does the checking so you don't have to
   ================================================================ */

function isBundle(b){ return /^bundle/i.test(String(b.serviceLabel)); }
// ---------- Model calls ----------
// A model-call booking's service starts with "MODEL CALL — " then the style name. Its deposit is MODEL_DEPOSIT (non-refundable).
const MODEL_DEPOSIT = 30;
const MODEL_MINUTES = 210;
function isModel_(b){ return /^MODEL CALL/i.test(String(b && b.serviceLabel || "")); }
function modelStyle_(b){ return String(b.serviceLabel || "").replace(/^MODEL CALL\s*[—-]\s*/i, "").split(" (")[0].trim(); }
// Deposit: model calls $30; when you're providing the hair it's half the total (you're buying the hair up front); otherwise the normal deposit.
const HAIR_DEPOSIT_PCT = 0.5;
function depositFor_(b){
  if(isModel_(b)) return MODEL_DEPOSIT;
  const base = getSettings().depositAmount, total = Number(b && b.total);
  if(b && !isBundle(b) && needsHairFromMe(b) && total > 0) return Math.max(base, Math.round(total * HAIR_DEPOSIT_PCT));
  return base;
}
const MODEL_DEPOSIT_HOURS = 24;   // model-call deposits are due within this many hours of approval
// When a model's deposit is due (ISO), or "" if not a model / already paid / not approved yet.
function modelDepositDue_(b){
  if(!isModel_(b) || isPaid(b) || b.status !== "approved") return "";
  const t = Date.parse(String(b.approvedAt || "")); return isNaN(t) ? "" : new Date(t + MODEL_DEPOSIT_HOURS * 3600000).toISOString();
}
function isoOf_(us){ const m = String(us || "").match(/^(\d{2})\/(\d{2})\/(\d{4})$/); return m ? m[3] + "-" + m[1] + "-" + m[2] : ""; }
function minsOf_(t){ const m = String(t || "").match(/^(\d{1,2}):(\d{2})\s*(AM|PM)?$/i); if(!m) return null;
  let h = Number(m[1]) % 12; if(m[3] && m[3].toUpperCase() === "PM") h += 12; if(!m[3]) h = Number(m[1]); return h * 60 + Number(m[2]); }
// Who holds what between two dates: times only (no names), plus the style for model-call bookings.
function modelBusy_(from, to, all){
  return (all || readBookings()).filter(b => isActive(b) && !isBundle(b) && !isConsult(b)).map(b => {
    const d = isoOf_(asDate(b.date)); return { d: d, m: minsOf_(asTime(b.time)), style: isModel_(b) ? modelStyle_(b) : "" };
  }).filter(x => x.d && (!from || x.d >= from) && (!to || x.d <= to));
}

function isTakedown_(b){ return /^takedown/i.test(String(b.serviceLabel)); }
function isConsult(b){ return /^consultation/i.test(String(b.serviceLabel)); }

function isTrue(v){ return v === true || String(v).toUpperCase() === "TRUE"; }

function isPaid(b){ return b.depositPaid === true || String(b.depositPaid).toUpperCase() === "TRUE"; }

function isRefunded(b){ return b.depositRefunded === true || String(b.depositRefunded).toUpperCase() === "TRUE"; }

function isComp(b){ return b.kitComp === true || String(b.kitComp).toUpperCase() === "TRUE"; }

// Money actually received from the client (typed in by you). Blank = not recorded, so the booking total is used.
function hasReceived(b){ return String(b.amountPaid).trim() !== "" && !isNaN(Number(b.amountPaid)); }

// A grand total you typed on the Dashboard overrides the automatic one. Blank = automatic.
function hasGrandOverride(b){ return String(b.grandTotal).trim() !== "" && !isNaN(Number(b.grandTotal)); }

function isShipped(b){ return isTrue(b.shipped); }

function isServiced(b){ return isTrue(b.serviced); }

function isPacked(b){ return b.kitPacked === true || String(b.kitPacked).toUpperCase() === "TRUE"; }

// "Luxury" / "Mini" / "—" — which care kit to pack for this booking.
function kitTier(b){
  const t = String(b.giftKit) + " " + String(b.careKitCost);
  return /luxury/i.test(t) ? "Luxury" : /mini/i.test(t) ? "Mini" : "—";
}

function parseSubmitted(v){
  if(v instanceof Date) return v;
  if(typeof v === "number" && v > 1e11) return new Date(v);
  const s = String(v).trim();
  if(/^\d{12,13}$/.test(s)) return new Date(Number(s));
  const m = s.match(/^(\d{2})\/(\d{2})\/(\d{4}) (\d{1,2}):(\d{2}) (AM|PM)$/);
  if(!m) return null;
  return new Date(Number(m[3]), Number(m[1]) - 1, Number(m[2]), Number(m[4]) % 12 + (m[6] === "PM" ? 12 : 0), Number(m[5]));
}

function parseDay(b){
  const m = asDate(b.date).match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  return m ? new Date(Number(m[3]), Number(m[1]) - 1, Number(m[2])) : null;
}

function parseMinutes(b){
  const m = asTime(b.time).match(/^(\d{1,2}):(\d{2}) (AM|PM)$/);
  return m ? (Number(m[1]) % 12 + (m[3] === "PM" ? 12 : 0)) * 60 + Number(m[2]) : null;
}

function dayKey(d){ return d.getFullYear() * 10000 + (d.getMonth() + 1) * 100 + d.getDate(); }

// How long a pending request has been waiting, and whether it's past your reply promise.
function waitInfo(b, responseHours){
  const d = parseSubmitted(b.submittedAt);
  if(!d) return { text: "—", overdue: false };
  const h = (Date.now() - d.getTime()) / 3600000;
  const text = h < 1 ? "<1h" : h < 24 ? Math.floor(h) + "h" : Math.floor(h / 24) + "d " + Math.floor(h % 24) + "h";
  return { text: text, overdue: h >= (responseHours || getSettings().responseHours) };
}

function normName(s){ return String(s).toLowerCase().replace(/[^a-z ]/g, "").trim(); }
function normIg(s){ return String(s).toLowerCase().replace(/[^a-z0-9._]/g, ""); }

// For a Couple's/Bestie Deal: find the partner's own booking (matched by their phone,
// Instagram, or name as the client typed it).
function findPartner(a, live){
  const pName = normName(a.partnerName), pPhone = phoneKey(a.partnerContact), pIg = normIg(a.partnerContact);
  return live.find(b => {
    if(b.row === a.row || phoneKey(b.phone) === phoneKey(a.phone) || b.bookingType !== a.bookingType) return false;
    const byContact = (pPhone.length === 10 && phoneKey(b.phone) === pPhone) || (pIg.length > 2 && pIg === normIg(b.ig));
    const bn = normName(b.name);
    const byName = pName.length >= 3 && bn && (bn === pName || bn.indexOf(pName) !== -1 || pName.indexOf(bn) !== -1);
    return byContact || byName;
  });
}

// One line of "things to look at" per booking, keyed by sheet row. ⚠ = needs your attention.
function computeChecks(all, minGapMinutes){
  minGapMinutes = minGapMinutes || getSettings().minGapMinutes;
  const notes = {};
  const add = (row, t) => (notes[row] = notes[row] || []).push(t);
  const live = all.filter(isActive);

  // no-show policy: no rebooking after a no-show
  live.forEach(b => {
    const key = phoneKey(b.phone);
    if(!key) return;
    const ns = all.filter(x => x.status === "no-show" && phoneKey(x.phone) === key);
    if(ns.length) add(b.row, "⚠ No-show on record (" + (asDate(ns[ns.length - 1].date) || "date unknown") + ") — policy: no rebooking");
  });

  // double-booking: two appointments too close together on the same day
  const slots = live.filter(b => !isBundle(b)).map(b => ({ b: b, day: parseDay(b), min: parseMinutes(b) }))
                    .filter(s => s.day && s.min !== null);
  slots.forEach((a, i) => slots.forEach((c, j) => {
    if(i < j && dayKey(a.day) === dayKey(c.day) && Math.abs(a.min - c.min) < minGapMinutes){
      add(a.b.row, "⚠ Too close to " + c.b.name + " (" + asTime(c.b.time) + ")");
      add(c.b.row, "⚠ Too close to " + a.b.name + " (" + asTime(a.b.time) + ")");
    }
  }));

  // Couple's / Bestie Deal: has the partner booked, and on a different day?
  live.filter(b => b.bookingType === "couple" || b.bookingType === "bestie").forEach(a => {
    const label = a.bookingType === "couple" ? "Couple Booking" : "Bestie Booking";
    const partner = findPartner(a, live);
    if(!partner) add(a.row, "⚠ " + label + ": " + (a.partnerName || a.partnerContact || "partner") + " hasn't booked yet");
    else if(asDate(partner.date) && asDate(partner.date) === asDate(a.date)) add(a.row, "⚠ " + label + ": same day as " + partner.name + " (must be different days)");
    else add(a.row, "✓ " + label + ": " + partner.name + " booked " + (asDate(partner.date) || "(no date)"));
  });

  const out = {};
  Object.keys(notes).forEach(r => out[r] = notes[r].join(" · "));
  return out;
}

// Keeps the "checks" column current (only writes cells that actually changed).
function syncChecks(all){
  const sheet = getSheet();
  const cols = getColumns(sheet).map;
  const checks = computeChecks(all, getSettings().minGapMinutes);
  all.forEach(b => {
    const t = checks[b.row] || "";
    if(String(b.checks) !== t){ setCell(sheet, cols, "checks", b.row, t); b.checks = t; }
  });
}

function hasWarning(b){ return !!b.dealAlert || String(b.checks).indexOf("⚠") !== -1; }

// --- ready-to-send text messages (copy, paste, send) ---

function firstName(b){ return String(b.name).trim().split(/\s+/)[0] || "there"; }

function whenText(b){
  const d = asDate(b.date), t = asTime(b.time);
  return d ? (t ? d + " at " + t : d) : "your requested date";
}

function messageFor(b, depositAmount){
  depositAmount = depositFor_(b);
  const hi = "Hi " + firstName(b) + "! ";
  if(isBundle(b) && b.status !== "denied")
    return hi + "Thanks for your bundle request! I'm confirming pricing and shipping timing and will text you your final price and pickup date shortly.";
  if(b.status === "pending")
    return hi + "Your " + b.serviceLabel + " on " + whenText(b) + " is approved! To lock in your spot, please send the $" + depositAmount +
           " deposit to " + CASHTAG + " on Cash App (it comes off your total at your appointment). Thank you!" +
           (manageUrl(b) ? " Please fill out your hair check-in and manage your appointment here: " + manageUrl(b) : "");
  if(b.status === "approved" && !isPaid(b))
    return hi + "Just a reminder to send your $" + depositAmount + " deposit to " + CASHTAG + " on Cash App to keep your spot on " + whenText(b) + ". Thank you!";
  if(b.status === "approved")
    return hi + "Reminder: your appointment is " + whenText(b) + ". Please come with your hair already washed and dried (I don't currently offer washing/drying services) and let me know ASAP if anything changes. See you soon!";
  return "";
}

function messageLabel(b){
  if(isBundle(b)) return "Bundle update";
  return b.status === "pending" ? "Approval text" : (b.status === "approved" && !isPaid(b)) ? "Deposit reminder" : b.status === "approved" ? "Appointment reminder" : "";
}


/* ================================================================
   4. SAVING BOOKINGS (called by the website)
   ================================================================ */

function withLock(fn){                    // stops two simultaneous bookings from colliding
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function formatDateStr(d){                // "2026-09-25" -> "09/25/2026" (plain text on purpose)
  const p = String(d || "").split("-");
  return p.length === 3 ? p[1] + "/" + p[2] + "/" + p[0] : (d || "");
}

function formatTimeStr(t){                // "15:46" -> "3:46 PM"
  const p = String(t || "").split(":");
  if(p.length < 2) return t || "";
  let h = parseInt(p[0], 10);
  const ampm = h >= 12 ? "PM" : "AM";
  h = h % 12 || 12;
  return h + ":" + p[1] + " " + ampm;
}

function formatTimestamp(ms){
  return Utilities.formatDate(new Date(ms), Session.getScriptTimeZone(), "MM/dd/yyyy hh:mm a");
}

const PHOTO_MAX_CHUNKS = 100;                           // 100 pieces of ~2.4 KB = ~240 KB per photo

// Stitches the uploaded pieces of each photo back into a data URL. Skips any photo with a missing piece.
function photosFromCache(refs){
  const cache = CacheService.getScriptCache();
  const out = [];
  (refs || []).slice(0, 3).forEach(r => {
    const n = Number(r && r.n), id = String(r && r.id || "");
    if(!/^[A-Za-z0-9_]{6,60}$/.test(id) || !(n > 0 && n <= PHOTO_MAX_CHUNKS)) return;
    const keys = [];
    for(let i = 0; i < n; i++) keys.push("ph_" + id + "_" + i);
    const got = cache.getAll(keys);
    const parts = keys.map(k => got[k]);
    if(parts.some(p => p === undefined || p === null)) return;
    cache.removeAll(keys);
    out.push(parts.join(""));
  });
  return out;
}

function savePhotos(photos){
  if(!photos || !photos.length) return [];
  const folders = DriveApp.getFoldersByName(PHOTO_FOLDER_NAME);
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(PHOTO_FOLDER_NAME);
  const urls = [];
  photos.forEach((dataUrl, i) => {
    try{
      const comma = dataUrl.indexOf(",");
      const type = dataUrl.substring(0, comma).match(/data:(.*?);base64/)[1];
      const blob = Utilities.newBlob(Utilities.base64Decode(dataUrl.substring(comma + 1)), type, "photo_" + Date.now() + "_" + i + ".jpg");
      const file = folder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      urls.push(file.getUrl());
    }catch(e){ /* skip a bad photo rather than failing the whole booking */ }
  });
  return urls;
}

// Blocks rapid duplicate submissions (accidental double-clicks, or a script hammering the
// public create endpoint) from the same phone number. Looks like a normal success to whoever
// sent it — it just doesn't actually save a second row — so it gives an attacker no signal.
// "Are you okay with photos/videos of your hair for my page?" — asked on the booking form, saved word for word.
const CONTENT_ANSWERS = ["Yes, photos & videos are fine", "Yes, but keep my face out", "No, please don't post me"];

const CREATE_RATE_LIMIT_SECONDS = 30;
function isRecentDuplicate(all, phone){
  const key = phoneKey(phone);
  if(!key) return false;
  return all.some(b => {
    if(phoneKey(b.phone) !== key) return false;
    const t = parseSubmitted(b.submittedAt);
    return t && (Date.now() - t.getTime()) < CREATE_RATE_LIMIT_SECONDS * 1000;
  });
}

/* ---------- REGULAR CLIENTS ----------
   A returning client can open "Regular client?" on the booking page, type their name and your code, and get their
   regular price. The code and the list of regulars (with each person's own installation-only price) live in your
   Sheet's private settings, so nothing secret is in the public website. The code is checked here, not on the website. */
const REGULAR_DEFAULT_RATE = 150;                                // installation-only price for regulars with no personal price
function normName_(s){ return String(s || "").toLowerCase().replace(/[^a-z0-9 ]/g, " ").replace(/\s+/g, " ").trim(); }
function sameText_(a, b){                                        // compares without stopping at the first difference
  a = String(a); b = String(b);
  let d = a.length ^ b.length; const n = Math.max(a.length, b.length);
  for(let i = 0; i < n; i++) d |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0);
  return d === 0;
}
function regularCode_(){ try{ return String(PropertiesService.getScriptProperties().getProperty("regularCode") || "").trim(); }catch(e){ return ""; } }
function regularsConfig_(){
  const c = cfgGet_("cfg_regulars", {}) || {};
  const rate = cfgMoney_(c.rate);
  return {
    rate: rate === null ? REGULAR_DEFAULT_RATE : rate,
    clients: (Array.isArray(c.clients) ? c.clients : []).slice(0, 500)
      .map(x => ({ name: clip(x && x.name, 80).trim(), phone: clip(x && x.phone, 30).trim(), rate: cfgMoney_(x && x.rate), note: clip(x && x.note, 80).trim() }))
      .filter(x => x.name)
  };
}
// { ok:true, name, first, rate } when the code is right AND the name is on your regulars list; otherwise { ok:false, error }.
// The same message is used for a wrong code and an unknown name, so nobody can use it to find out who your regulars are.
function regularLookup_(name, code){
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get("regFails") || 0);
  if(fails >= 15) return { ok: false, error: "Too many tries. Please wait a few minutes, or DM me." };
  const want = regularCode_().toUpperCase().replace(/\s+/g, ""), got = String(code || "").toUpperCase().replace(/\s+/g, "");
  const cfg = regularsConfig_(), key = normName_(name);
  const hit = key ? cfg.clients.find(c => normName_(c.name) === key) : null;
  if(!want || !got || !sameText_(want, got) || !hit){
    try{ cache.put("regFails", String(fails + 1), 900); }catch(e){}
    return { ok: false, error: "I couldn't match that name and code. Check the spelling, or DM me." };
  }
  return { ok: true, name: hit.name, first: hit.name.split(/\s+/)[0], rate: hit.rate !== null ? hit.rate : cfg.rate };
}
function isRegularVerified_(b){ return String(b && b.regular || "").indexOf("verified:") === 0; }
function regularRateOf_(b){ return isRegularVerified_(b) ? Number(String(b.regular).split(":")[1]) : null; }

// What your admin Settings show and edit.
function regularsAdmin_(){ const c = regularsConfig_(); return { code: regularCode_(), rate: c.rate, defaultRate: REGULAR_DEFAULT_RATE, clients: c.clients }; }
function handleRegularsSave(body){
  const code = String(body.code === undefined ? regularCode_() : body.code).trim();
  if(code && !/^[A-Za-z0-9]{4,20}$/.test(code)) return { ok: false, error: "The code can use letters and numbers only, 4 to 20 characters (or leave it blank to turn regular pricing off)." };
  const rate = cfgMoney_(body.rate);
  if(rate === null) return { ok: false, error: "Type the regular installation-only price as a number, like 150." };
  const seen = {}, clients = [];
  (Array.isArray(body.clients) ? body.clients : []).slice(0, 500).forEach(x => {
    const name = clip(x && x.name, 80).trim(), k = normName_(name);
    if(!name || seen[k]) return;
    seen[k] = true;
    clients.push({ name: name, phone: clip(x.phone, 30).trim(), rate: (x.rate === "" || x.rate === null || x.rate === undefined) ? null : cfgMoney_(x.rate), note: clip(x.note, 80).trim() });
  });
  PropertiesService.getScriptProperties().setProperty("regularCode", code);
  cfgSet_("cfg_regulars", { rate: rate, clients: clients });
  return { ok: true, regulars: regularsAdmin_() };
}

function handleCreate(body){
  return withLock(() => {
    const sheet = getSheet();
    const cols = getColumns(sheet);
    const all = readBookings();

    if(isRecentDuplicate(all, body.phone)) return { ok: true, key: "" };

    const modelCall = /^MODEL CALL/i.test(String(body.serviceLabel || ""));
    if(modelCall){
      const style = modelStyle_({ serviceLabel: body.serviceLabel }), d = String(body.date || "").slice(0, 10), m = minsOf_(body.time);
      const busy = modelBusy_(d, d, all);
      const spots = Math.max(1, Math.min(3, Number(body.modelSpots) || 1));   // most styles take 1 model; the site says if one takes more
      if(modelBusy_("", "", all).filter(x => x.style && x.style.toLowerCase() === style.toLowerCase()).length >= spots) return { ok: false, error: "taken-style" };
      if(m !== null && busy.some(x => x.m !== null && Math.abs(x.m - m) < MODEL_MINUTES)) return { ok: false, error: "taken-slot" };
    }

    // Returning client: copy their most recent hair check-in onto this booking, so they're only asked to update it
    // if their hair has changed. (Matched by phone number, like visit counts. Not for bundle orders or consultations.)
    const takedown = /^takedown/i.test(String(body.serviceLabel || ""));
    const carried = (takedown || /bundle|consult|^MODEL CALL/i.test(String(body.serviceLabel || ""))) ? null : lastCheckIn_(all, body.phone);
    if(carried){
      body.notes = "↺ Returning client: hair check-in carried over from " + carried.when + ". She'll update it only if her hair has changed."
        + (body.notes ? " " + body.notes : "");
    }

    // Booked from the Regulars page: note it for you either way, so the price is easy to check before approving.
    let regularRate = "";                                  // "checked" = booked with the right regulars password, "unverified" = it didn't match
    if(body.regularKey){
      const ok = checkRegulars_(body.regularKey) === "ok";
      regularRate = ok ? "checked" : "unverified";
      body.notes = (ok ? "★ Regulars' rate (password checked)." : "⚠ Booked at the regulars' rate but the password didn't check out — confirm the price before approving.")
        + (body.notes ? " " + body.notes : "");
    }

    const dealKeys = String(body.dealKeys || "").split(",").map(s => s.trim()).filter(Boolean);
    const dealAlert = dealAlertFor(all, body.phone, dealKeys, -1);
    const visitCount = approvedCount(all, body.phone, -1) + 1;        // their Nth visit IF approved
    const loyaltyFlag = visitCount % LOYALTY_SURPRISE_EVERY === 0;
    const sentRefs = (body.photoIds || []).length;
    const photoUrls = savePhotos((body.photos || []).concat(photosFromCache(body.photoIds)));
    if(sentRefs && photoUrls.length < sentRefs)
      body.notes = (body.notes ? body.notes + " " : "") + "(" + (sentRefs - photoUrls.length) + " reference photo(s) failed to save — ask the client to DM them on IG)";
    const id = "b_" + Date.now() + "_" + Math.floor(Math.random() * 10000);
    let regularMark = "";                                  // "" = new client, "verified:150" = regular (name + code matched), "unverified" = said regular but didn't match
    if(body.regular && body.regular.acct){                // signed in to My Ehiffect: on your Regulars list = verified
      const h = acctByToken_(body.regular.acct), last = h ? clientBookings_(h.a.email).slice(-1)[0] || {} : null;
      const rg = h ? regularFor_(h.a.name || last.name, h.a.phone || last.phone) : null;
      regularMark = rg ? "verified:" + rg.rate : "unverified";
    }else if(body.regular){ const rg = regularLookup_(body.regular.name, body.regular.code); regularMark = rg.ok ? "verified:" + rg.rate : "unverified"; }

    const values = {
      id: id, name: body.name || "", phone: fmtPhone(body.phone), ig: body.ig || "", email: String(body.email || "").trim(),
      date: formatDateStr(body.date), time: formatTimeStr(body.time), notes: body.notes || "",
      serviceLabel: body.serviceLabel || "", total: body.total || 0, status: "pending",
      submittedAt: formatTimestamp(Date.now()), photoUrls: photoUrls.join("|"),
      dealsUsed: body.dealsLabel || "", bookingType: body.bookingType || "solo",
      partnerName: body.partnerName || "", partnerContact: body.partnerContact || "",
      giftKit: body.giftKit || "", careKitCost: body.careKitCost || "", kitComp: false, kitPacked: false,
      visitCount: visitCount, loyaltyFlag: loyaltyFlag, dealKeys: dealKeys.join(", "), dealAlert: dealAlert,
      depositPaid: false, depositRefunded: false, checks: "", approvalEmailed: false,
      shipped: false, serviced: false, servicedOn: "", manageToken: newToken_(),
      contentOk: CONTENT_ANSWERS.indexOf(body.contentOk) !== -1 ? body.contentOk : "",
      regular: regularMark,
      regularRate: regularRate,
      city: /^\d{4}-\d{2}-\d{2}$/.test(String(body.date || "")) ? cityOnDate_(String(body.date)) : (CITIES.indexOf(body.city) !== -1 ? body.city : "")
    };
    if((modelCall || takedown) && body.checkIn && typeof body.checkIn === "object"){
      const answers = {};
      Object.keys(body.checkIn).slice(0, 20).forEach(k => { answers[clip(k, 60)] = clip(body.checkIn[k], 600); });
      values.checkIn = JSON.stringify(answers); values.checkInAt = formatTimestamp(Date.now()); values.checkInPhotos = photoUrls.join("|");
    }
    else if(carried){
      const answers = Object.assign({}, carried.answers);
      answers[CARRIED_KEY] = carried.when;
      values.checkIn = JSON.stringify(answers); values.checkInAt = carried.at; values.checkInPhotos = carried.photos;
    }
    const row = new Array(cols.width).fill("");           // each value goes under its own header
    Object.keys(values).forEach(f => { row[cols.map[f]] = values[f]; });
    // Not sheet.appendRow(): formatBookingsSheet formats 1000 rows ahead, which makes Sheets
    // think those blank rows are "used" — appendRow would then drop new bookings at row 1000+
    // instead of right after your real data. Compute the real next row ourselves instead.
    const targetRow = (all.length ? Math.max.apply(null, all.map(b => b.row)) : 1) + 1;
    sheet.getRange(targetRow, 1, 1, cols.width).setValues([row]);

    const updated = readBookings();                       // recheck everything now that this booking exists
    syncChecks(updated);
    const mine = updated.find(b => b.id === id);
    values.checks = mine ? mine.checks : "";

    sendBookingEmail(body, values, photoUrls);
    if(mine) emailRequestReceived(mine);                  // client's "we got your request" email, with their manage link
    refreshSoon();
    return { ok: true, key: id };
  });
}

function sendBookingEmail(body, v, photoUrls){
  try{
    sendMail_({
      to: OWNER_EMAIL,
      subject: (hasWarning(v) ? "⚠ HEADS UP — " : "") + (isSqueeze(v) ? (/LESS THAN 24 HRS/.test(String(v.serviceLabel)) ? "⏰⚡ LAST-MINUTE SQUEEZE-IN — " : "⚡ SQUEEZE-IN — ") : "") + "New Ehiffect booking request — " + (v.name || "unknown"),
      body:
        (v.dealAlert ? "⚠ DEAL ALERT: " + v.dealAlert + "\n" : "") +
        (v.checks ? "CHECKS: " + v.checks + "\n" : "") +
        (v.dealAlert || v.checks ? "\n" : "") +
        "New booking request!\n\n" +
        (v.regular ? "REGULAR CLIENT: " + (String(v.regular).indexOf("verified:") === 0 ? "name and code matched your regulars list. Installation-only rate: $" + String(v.regular).split(":")[1] : "they used the regular option but the name or code did NOT match. Treat as a new client.") + "\n\n" : "") +
        "Name: " + v.name + "\nPhone: " + v.phone + "\nIG: " + v.ig + "\n" +
        "Service: " + v.serviceLabel + "\n" +
        (v.dealsUsed ? "Deals: " + v.dealsUsed + "\n" : "") +
        (v.bookingType !== "solo" ? "Booking type: " + v.bookingType + " — partner: " + v.partnerName + " " + v.partnerContact + "\n" : "") +
        (v.giftKit ? "Care kit: " + v.giftKit + "\n" : "") +
        (v.careKitCost ? "Bundle care kit: " + v.careKitCost + "\n" : "") +
        "Total: $" + v.total + "\n" +
        "Preferred date/time: " + v.date + " " + v.time + "\n" +
        "Notes: " + v.notes + "\n" +
        (v.contentOk ? "Photos/videos for your page: " + v.contentOk + "\n" : "") +
        (photoUrls.length ? "Photos:\n" + photoUrls.join("\n") + "\n" : "") +
        (v.loyaltyFlag ? "\n🎉 If approved, this would be visit #" + v.visitCount + " for this client — surprise loyalty gift time!\n" : "") +
        "\nApprove or deny it from your dashboard."
    });
  }catch(err){ /* an email hiccup must never block the booking from saving */ }
}

function handleUpdateStatus(body){
  return withLock(() => {
    const sheet = getSheet();
    const cols = getColumns(sheet).map;
    const target = readBookings().find(b => b.id === body.key);
    if(!target) return { ok: false };
    setCell(sheet, cols, "status", target.row, body.status);
    if(body.status === "approved"){
      applyApproval(sheet, cols, target.row);
      sendApprovalEmail(target);
    }
    if(body.status === "denied" || body.status === "cancelled") emailStatusChange(target, body.status);
    refreshSoon();
    return { ok: true };
  });
}

// Emails the client once you approve their booking — only if they gave an email (it's optional
// on the site). Reuses the same approval wording as the copy-paste text on your Dashboard.
// A spaced-out, email-shaped version of the approval message — messageFor() is written as one
// dense sentence for a text message, which reads as a cramped wall of text in an email inbox.
function approvalEmailBody(b, depositAmount){
  depositAmount = depositFor_(b);
  const lines = [
    "Hi " + firstName(b) + ",",
    "",
    isBundle(b) ? "Good news, I'm confirming your bundle order!" : "Good news, your appointment is approved!",
    "",
    "Service: " + b.serviceLabel,
    "When: " + whenText(b),
    ""
  ];
  if(isBundle(b)){
    lines.push("I'll text you shortly to confirm your final price and pickup date.");
  }else{
    lines.push("To lock in your spot, please send a $" + depositAmount + " deposit to " + CASHTAG + " on Cash App.");
    lines.push("This comes off your total at your appointment.");
  }
  lines.push("");
  lines.push("Questions? Just reply to this email or DM @ehiffect on Instagram.");
  lines.push("");
  lines.push("See you soon!");
  return lines.join("\n");
}

function sendApprovalEmail(b){
  if(!b.email || isTrue(b.approvalEmailed)) return;      // no address, or they already got this email
  try{
    const sh = getSheet(), cm = getColumns(sh).map;
    if(!b.manageToken){ b.manageToken = newToken_(); setCell(sh, cm, "manageToken", b.row, b.manageToken); }
    if(!emailApproved(b)) throw new Error("the email could not be sent");
    try{ setCell(sh, cm, "approvalEmailed", b.row, true); }catch(markErr){}
  }catch(err){
    // Never let an email hiccup block the status update — but tell you about it instead of
    // failing completely silently, so a bad address or quota issue doesn't go unnoticed.
    try{
      sendMail_({
        to: OWNER_EMAIL,
        subject: "⚠ Approval email to " + (b.name || "a client") + " failed to send",
        body: "Tried to email " + (b.email || "(no email)") + " when approving this booking, but it failed:\n\n" + err.message
      });
    }catch(err2){ /* truly nothing more we can do here */ }
  }
}


function handleSetDeposit(body){
  return withLock(() => {
    const sheet = getSheet();
    const cols = getColumns(sheet).map;
    const target = readBookings().find(b => b.id === body.key);
    if(!target) return { ok: false };
    setCell(sheet, cols, "depositPaid", target.row, !!body.paid);
    if(body.paid && !isTrue(target.depositEmailed)){ target.depositPaid = true; if(emailDepositReceived(target)) setCell(sheet, cols, "depositEmailed", target.row, true); }
    refreshSoon();
    return { ok: true };
  });
}


/* ================================================================
   5. WEBSITE API
   ================================================================ */

function json(obj){
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function toWebsiteShape(b, settings){
  const wait = waitInfo(b, settings.responseHours);
  return {
    key: b.id, name: b.name, phone: fmtPhone(b.phone), ig: b.ig, date: asDate(b.date), time: asTime(b.time), notes: b.notes,
    serviceLabel: b.serviceLabel, total: b.total, status: b.status, submittedAt: asText(b.submittedAt),
    photos: b.photoUrls ? String(b.photoUrls).split("|") : [], dealsUsed: b.dealsUsed || "",
    bookingType: b.bookingType || "solo", partnerName: b.partnerName || "", partnerContact: b.partnerContact || "",
    giftKit: b.giftKit || "", careKitCost: b.careKitCost || "", kitComp: isComp(b), visitCount: b.visitCount || 0,
    loyaltyFlag: b.loyaltyFlag || false, dealKeys: b.dealKeys || "", dealAlert: b.dealAlert || "",
    depositPaid: isPaid(b), depositRefunded: isRefunded(b), checks: b.checks || "", kit: kitTier(b), isBundle: isBundle(b),
    waiting: b.status === "pending" ? wait.text : "", overdue: b.status === "pending" && wait.overdue,
    text: messageFor(b, settings.depositAmount), textLabel: messageLabel(b), deposit: depositFor_(b), isModel: isModel_(b),
    email: b.email || "", manageUrl: manageUrl(b),
    request: hasRequest(b) ? { date: asDate(b.reqDate), time: asTime(b.reqTime), reason: String(b.reqReason || ""), within24: isTrue(b.reqWithin24) } : null,
    lateNote: String(b.lateNote || ""), checkIn: readCheckIn(b), checkInPhotos: b.checkInPhotos ? String(b.checkInPhotos).split("|") : [],
    thread: readThread(b), needsReply: isTrue(b.threadNeedsReply), cancelInfo: String(b.cancelInfo || "")
  };
}

function doGet(e){
  const action = e.parameter.action;

  if(action === "list"){
    const auth = checkAdmin_(e.parameter.key);
    if(auth !== "ok") return json({ error: auth });
    const settings = getSettings();
    return json({ bookings: readBookings().map(b => toWebsiteShape(b, settings)) });
  }

  // Regular-client price check: name + code in, installation-only rate out (or one generic "couldn't match" answer).
  if(action === "regularCheck"){
    let rb = {}; try{ rb = JSON.parse(e.parameter.payload || "{}"); }catch(err){}
    const r = regularLookup_(rb.name, rb.code);
    return json(r.ok ? { ok: true, name: r.name, first: r.first, rate: r.rate } : { ok: false, error: r.error });
  }

  // Privacy-friendly: answers yes/no for ONE phone number, never exposes the client list.
  if(action === "checkVisits"){
    const count = approvedCount(readBookings(), e.parameter.phone || "", -1);
    return json({ approvedCount: count, isFirstTime: count === 0 });
  }

  // Whole days already spoken for — just dates, no names/phones, so the site's calendar can
  // grey them out for new bookers. A day closes the moment someone books it (pending or
  // approved) and reopens as soon as that booking is denied, cancelled, rescheduled, or no-show.
  // Bundle orders (pickup, not a chair slot) and consultations (a phone call) never block a day.
  if(action === "modelBusy"){
    const from = String(e.parameter.from || "").slice(0, 10), to = String(e.parameter.to || "").slice(0, 10);
    return json({ ok: true, busy: modelBusy_(from, to) });
  }
  if(action === "takenDates"){
    const dates = readBookings()
      .filter(b => isActive(b) && !isBundle(b) && !isConsult(b))
      .map(b => asDate(b.date))
      .filter(Boolean);
    return json({ dates: Array.from(new Set(dates)), daysOff: getDaysOff().map(d => ({ start: d.start, end: d.end, squeeze: d.squeeze === true })) });
  }

  // One small piece of a reference photo (photos are too big for the booking request itself).
  // Held briefly in the script cache until the booking arrives and stitches them together.
  if(action === "photoChunk"){
    const id = String(e.parameter.id || ""), i = Number(e.parameter.i), data = String(e.parameter.data || "");
    if(!/^[A-Za-z0-9_]{6,60}$/.test(id) || !(i >= 0 && i < PHOTO_MAX_CHUNKS) || !data) return json({ error: "bad chunk" });
    CacheService.getScriptCache().put("ph_" + id + "_" + i, data, 1800);
    return json({ ok: true });
  }

  // The client's "Manage my appointment" page. Only works with the booking's private link code.
  if(action === "manage"){
    let body;
    try{ body = JSON.parse(e.parameter.payload); }catch(err){ return json({ ok: false, error: "bad payload" }); }
    return json(handleManage(body));
  }

  // The admin site (admin.html). Same passcode as your dashboard.
  if(["adminData", "emailDraft", "adminAct", "adminCreate", "customEmail", "saveTemplate", "setDaysOff", "adminDelete", "inquiryDone", "saveConfig", "feedbackShow", "feedbackHide", "feedbackAdd", "chatList", "chatGet", "chatSend", "chatDelete", "inviteList", "inviteSend"].indexOf(action) !== -1){
    let body;
    try{ body = JSON.parse(e.parameter.payload); }catch(err){ return json({ ok: false, error: "bad payload" }); }
    const auth = checkAdmin_(body.adminKey); if(auth !== "ok") return json({ ok: false, error: auth });
    // The admin page retries when a phone connection drops. A retry carries the same reqId, so a save (or an
    // email) that already went through is never done twice — the first answer is simply handed back.
    const rid = body.reqId && action !== "adminData" ? "rq_" + String(body.reqId).replace(/[^A-Za-z0-9_-]/g, "").slice(0, 40) : "";
    if(rid){ try{ const hit = CacheService.getScriptCache().get(rid); if(hit) return json(JSON.parse(hit)); }catch(err){} }
    try{
      const result = adminApi(action, body);
      if(rid){ try{ const t = JSON.stringify(result); if(t.length < 90000) CacheService.getScriptCache().put(rid, t, 600); }catch(err){} }
      return json(result);
    }catch(err){ return json({ ok: false, error: String(err && err.message || err) }); }
  }

  // "My Ehiffect": client sign-in by emailed code, their chat with you and their service history.
  if(action === "account"){
    let body;
    try{ body = JSON.parse(e.parameter.payload); }catch(err){ return json({ ok: false, error: "bad payload" }); }
    try{ return json(handleAccount(body)); }catch(err){ return json({ ok: false, error: "Couldn't reach me right now. Please try again in a bit." }); }
  }

  // The website's Regulars page: a correct password unlocks the regulars' prices.
  if(action === "regulars"){
    let body;
    try{ body = JSON.parse(e.parameter.payload); }catch(err){ return json({ ok: false, error: "bad payload" }); }
    const auth = checkRegulars_(body.password);
    if(auth === "ok") return json({ ok: true, prices: REGULAR_PRICES });
    return json({ ok: false, error: auth });
  }

  // Live prices / deals / weekly hours for the website (public: nothing private in here).
  if(action === "config"){ try{ return json(publicConfig_()); }catch(err){ return json({ ok: false }); } }

  // The anonymous feedback form (#feedback on the website).
  if(action === "feedback"){
    let body;
    try{ body = JSON.parse(e.parameter.payload); }catch(err){ return json({ ok: false, error: "bad payload" }); }
    try{ return json(handleFeedback(body)); }catch(err){ return json({ ok: false, error: "Couldn't send right now. Please try again in a bit." }); }
  }

  // A question typed into the website's "Ask me a question" form.
  if(action === "inquiry"){
    let body;
    try{ body = JSON.parse(e.parameter.payload); }catch(err){ return json({ ok: false, error: "bad payload" }); }
    try{ return json(handleInquiry(body)); }catch(err){ return json({ ok: false, error: "Couldn't send — please DM @ehiffect on Instagram." }); }
  }

  if(action === "decideRequest" || action === "reply"){
    let body;
    try{ body = JSON.parse(e.parameter.payload); }catch(err){ return json({ error: "bad payload" }); }
    const auth = checkAdmin_(body.adminKey); if(auth !== "ok") return json({ error: auth });
    return json(action === "reply" ? handleReply(body) : handleDecideRequest(body));
  }

  if(action === "create" || action === "updateStatus" || action === "setDeposit"){
    let body;
    try{ body = JSON.parse(e.parameter.payload); }
    catch(err){ return json({ error: "bad payload" }); }
    if(action !== "create"){ const auth = checkAdmin_(body.adminKey); if(auth !== "ok") return json({ error: auth }); }
    if(action === "create") return json(handleCreate(body));
    if(action === "updateStatus") return json(handleUpdateStatus(body));
    return json(handleSetDeposit(body));
  }

  return json({ error: "unknown action" });
}

// Fallback in case anything ever reaches doPost directly; the website doesn't rely on it.
function doPost(e){
  let body;
  if(e.parameter && e.parameter.payload) body = JSON.parse(e.parameter.payload);
  else if(e.postData && e.postData.contents) body = JSON.parse(e.postData.contents);
  else return json({ error: "no data received" });
  if(body.action === "create") return json(handleCreate(body));
  if(body.action === "updateStatus"){
    const auth = checkAdmin_(body.adminKey); if(auth !== "ok") return json({ error: auth });
    return json(handleUpdateStatus(body));
  }
  return json({ error: "unknown action" });
}


/* ================================================================
   CLIENT SELF-SERVICE — "Manage my appointment" links, client emails, and requests
   ================================================================
   Every booking gets a private link (a long random code, never a name or phone number).
   From that page the client can: reschedule, cancel, say they're running late, fill out the
   hair check-in (photos + questions), and message you. Anything that needs your OK shows up on
   the "Client Updates" tab, and you get an email each time.                                     */

const SITE_URL = "https://ehiffect.hair/";

function newToken_(){ return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, "").slice(0, 40); }
function manageUrl(b, tab){ return b && b.manageToken ? SITE_URL + "#manage=" + b.manageToken + (tab ? "&tab=" + tab : "") : ""; }
function nowStamp(){ return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "MM/dd/yyyy h:mm a"); }
function clip(s, n){ return String(s === undefined || s === null ? "" : s).trim().slice(0, n); }
function esc(s){ return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;"); }

// Gives every pending/approved booking a private link if it doesn't have one yet (older bookings).
function ensureTokens(all){
  const sheet = getSheet(), cm = getColumns(sheet).map;
  let n = 0;
  all.forEach(b => {
    if(!b.manageToken && isActive(b)){ b.manageToken = newToken_(); setCell(sheet, cm, "manageToken", b.row, b.manageToken); n++; }
  });
  return n;
}

function findByToken(token){
  token = String(token || "");
  if(!/^[a-f0-9]{32,48}$/.test(token)) return null;
  return readBookings().find(b => String(b.manageToken) === token) || null;
}

function apptStart(b){
  const d = parseDay(b); if(!d) return null;
  const m = parseMinutes(b);
  return new Date(d.getFullYear(), d.getMonth(), d.getDate(), 0, m === null ? 9 * 60 : m);
}
function hoursUntil(b){ const s = apptStart(b); return s ? (s.getTime() - Date.now()) / 3600000 : null; }
function readThread(b){ try{ const t = JSON.parse(b.thread || "[]"); return Array.isArray(t) ? t : []; }catch(e){ return []; } }
function readCheckIn(b){ try{ return JSON.parse(b.checkIn || "null"); }catch(e){ return null; } }
// A check-in copied over from a returning client's earlier booking carries this extra line, saying when it's from.
// It disappears the moment they send an updated check-in.
const CARRIED_KEY = "Carried over from";
function isCarriedCheckIn_(b){ const ci = readCheckIn(b); return !!(ci && ci[CARRIED_KEY]); }
// The newest hair check-in this phone number has sent on any earlier booking, or null.
function lastCheckIn_(all, phone){
  const key = phoneKey(phone || "");
  if(key.length < 10) return null;
  let best = null, bestTime = -1;
  all.forEach(b => {
    if(phoneKey(b.phone || "") !== key) return;
    const ci = readCheckIn(b); if(!ci) return;
    const day = parseDay(b), t = day ? day.getTime() : 0;
    if(t >= bestTime){ bestTime = t; best = b; }
  });
  if(!best) return null;
  const answers = Object.assign({}, readCheckIn(best)); delete answers[CARRIED_KEY];
  return { answers: answers, at: asText(best.checkInAt), photos: String(best.checkInPhotos || ""), when: "your " + (whenText(best) || "last") + " visit" };
}
function hasRequest(b){ return !!String(b.reqDate || "").trim(); }

function notifyMe(subject, body){ try{ sendMail_({ to: OWNER_EMAIL, subject: subject, body: body }); }catch(e){} }

// One branded email to a client: plain-text + simple HTML, with a pink "Manage my appointment" button.
function sendClientEmail(b, subject, paras, opts){
  opts = opts || {};
  if(!b || !String(b.email || "").trim()) return false;
  paras = paras.filter(Boolean);
  const link = opts.link === false ? "" : (opts.url || manageUrl(b, opts.tab));
  const label = opts.linkLabel || "Manage my appointment";
  const buttons = Array.isArray(opts.buttons) && opts.buttons.length ? opts.buttons.filter(x => x && x.url && x.label) : (link ? [{ label: label, url: link }] : []);
  const plain = ["Hi " + firstName(b) + ",", ""];
  paras.forEach(p => plain.push(p, ""));
  buttons.forEach(x => plain.push(x.label + ": " + x.url, ""));
  plain.push("Questions? Reply to this email or DM @ehiffect on Instagram.", "", "Ehi");
  const html =
    '<div style="font-family:Helvetica,Arial,sans-serif;max-width:520px;margin:0 auto;padding:8px;color:#211A1B;font-size:15px;line-height:1.6">' +
    '<p style="font-family:Georgia,serif;font-size:24px;margin:0">The Ehiffect</p>' +
    '<p style="color:#B85C82;font-size:11px;letter-spacing:.18em;margin:2px 0 22px">UNCOMPLICATED &amp; AT YOUR SERVICE</p>' +
    '<p>Hi ' + esc(firstName(b)) + ',</p>' +
    paras.map(p => '<p>' + esc(p).replace(/\n/g, '<br>') + '</p>').join('') +
    buttons.map((x, i) => '<p style="margin:' + (i ? '0 0 26px' : '26px 0 14px') + '"><a href="' + x.url + '" style="' +
      (i ? 'background:#FFFFFF;border:1px solid #E38AAE;color:#B85C82;' : 'background:#E38AAE;color:#241318;') +
      'text-decoration:none;padding:13px 22px;border-radius:2px;font-weight:bold;letter-spacing:.05em;display:inline-block">' + esc(x.label) + '</a></p>').join('') +
    '<p style="margin:22px 0 0">Ehi</p><p style="color:#8C7B7E;font-size:13px;margin-top:14px">Questions? Reply to this email or DM @ehiffect on Instagram.</p></div>';
  try{
    sendMail_({ to: String(b.email).trim(), subject: subject, body: plain.join("\n"), htmlBody: html, name: "The Ehiffect", replyTo: NOTIFY_EMAIL });
    logEmail_(b, subject);
    return true;
  }catch(err){
    notifyMe("⚠ Email to " + (b.name || "a client") + " failed to send", 'Tried to send "' + subject + '" to ' + b.email + ":\n\n" + err.message);
    return false;
  }
}

// Remembers every email sent to a client (newest last, last 25 kept) so the admin page can show the history.
/* ---------- AFTERCARE GUIDES ----------
   The full guides live on your website (the "Aftercare guide" page, one tab per service). The rebooking email links
   to the right one with a button. Only the title and the "when to come back" line are kept here.            */
const AFTERCARE_GUIDES = {
  si: { title: "Sew-In", page: "#aftercare",
    timing: "Sew-ins are best taken down by about 6–8 weeks, so that's a great time to book your takedown and your next install." },
  qw: { title: "Quick Weave", page: "#aftercare-quickweave",
    timing: "Quick weaves should come out within about 2–4 weeks, so start thinking about your removal and your next style." },
  braids: { title: "Braids & Twists", page: "#aftercare-braids", timing: "" },
  cornrows: { title: "Cornrows", page: "#aftercare-cornrows", timing: "" },
  crochet: { title: "Crochet", page: "#aftercare-crochet", timing: "" },
  takedown: { title: "Takedown", page: "#aftercare-takedown", timing: "" },
  general: { title: "Hair", page: "#aftercare-general", timing: "" }
};
function guideKey_(b){
  const t = String(b.serviceLabel || "");
  if(/takedown|removal/i.test(t)) return "takedown";
  if(/^sew-?in/i.test(t)) return "si";
  if(/^quick weave/i.test(t)) return "qw";
  if(/cornrow/i.test(t)) return "cornrows";
  if(/crochet/i.test(t)) return "crochet";
  if(/braid|twist|marley|micro|mini/i.test(t)) return "braids";
  return "general";
}
function guideUrl_(b){ return SITE_URL + AFTERCARE_GUIDES[guideKey_(b)].page; }
function rebookTiming_(b){ return AFTERCARE_GUIDES[guideKey_(b)].timing || ""; }

// "Thank you + aftercare + rebook" — sent once, after an appointment is wrapped up (or by the morning job if it was missed).
function maybeSendRebook_(b){
  try{
    if(getSiteConfig_().rebookEmails === false) return false;
    if(!b || !String(b.email || "").trim() || String(b.rebookEmailed || "").trim() !== "" || isBundle(b) || isConsult(b)) return false;   // "skipped" counts too
    if(b.status !== "approved" || !isServiced(b)) return false;
    const ok = sendTemplate(b, "rebook");
    if(ok){ const sh = getSheet(), cm = getColumns(sh).map; setCell(sh, cm, "rebookEmailed", b.row, true); }
    return ok;
  }catch(err){ console.error("rebook email failed: " + err); return false; }
}
// Morning safety net: anyone marked done in the last few days who didn't get the email yet.
function sendPendingRebooks_(){
  const cutoff = Utilities.formatDate(new Date(Date.now() - 4 * 86400000), Session.getScriptTimeZone(), "yyyy-MM-dd");
  readBookings().forEach(b => {
    const d = parseDay(b); if(!d) return;
    const iso = Utilities.formatDate(d, Session.getScriptTimeZone(), "yyyy-MM-dd");
    if(iso >= cutoff) maybeSendRebook_(b);
  });
}

function logEmail_(b, subject){
  try{
    const sh = getSheet(), cm = getColumns(sh).map, stamp = nowStamp();
    setCell(sh, cm, "lastEmail", b.row, subject + " → " + b.email + " · " + stamp);
    const cell = sh.getRange(b.row, cm.emailLog + 1);
    const lines = String(cell.getValue() || "").split("\n").filter(Boolean).slice(-24);
    lines.push(stamp + " · " + subject);
    cell.setValue(lines.join("\n"));
  }catch(e){}
}

/* ---------- EMAIL TEMPLATES (editable from the admin site → More → Emails) ----------
   Words in {curly braces} are filled in for each client:
   {first} {name} {service} {when} {oldWhen} {newWhen} {total} {deposit} {cashtag} {site}
   {estimate} {depositLine} {depositNote} {checkinLine} {within24Line} {nextSteps} {squeezeLine} {guideTitle} {rebookTiming} {payLine} {totalLines}
   A blank line starts a new paragraph. A paragraph that ends up empty is left out.
   "button" is the pink button's text (leave blank for no button).                              */
const EMAIL_DEFAULTS = {
  received: { label: "Request received", when: "Sent right after someone books",
    subject: "We got your request, please fill out your hair check-in", button: "Fill out my hair check-in",
    body: "Thank you for booking with The Ehiffect! I've received your request and I'll get back to you within 24 hours.\n\nService: {service}\nRequested: {when}\nEstimated total: {total}\n\n{squeezeLine}\n\nTo help me approve it, please fill out your hair check-in now: a few photos of your natural hair and some quick questions. It takes a couple of minutes, and I look it over before I confirm your appointment. Use the button below.\n\nYour appointment isn't confirmed yet. Once it's approved you'll get another email with {nextSteps}.\n\nNeed to change your date or cancel your request? Open the same link and use the buttons on that page." },
  receivedRegular: { label: "Request received (regular client)", when: "Sent right after a regular client books (name and code matched your list)",
    subject: "Welcome back, {first}! We got your request", button: "Fill out my hair check-in",
    body: "Welcome back to The Ehiffect! I'm so happy to have you in my chair again. I've received your request and I'll get back to you within 24 hours.\n\nService: {service}\nRequested: {when}\nYour regular client total: {total}\n\n{squeezeLine}\n\nYour regular client price is already included. To help me approve it, please fill out your hair check-in: a few fresh photos of your natural hair and some quick questions. It only takes a couple of minutes. Use the button below.\n\nYour appointment isn't confirmed yet. Once it's approved you'll get another email with {nextSteps}.\n\nNeed to change your date or cancel your request? Open the same link and use the buttons on that page." },
  approved: { label: "Approved", when: "When you approve a booking",
    subject: "Your Ehiffect appointment is approved! 💗", button: "Hair check-in & manage appointment",
    body: "Good news, your appointment is approved!\n\nService: {service}\nWhen: {when}\n\n{squeezeLine}\n\n{depositLine}\n\n{payLine}\n\nBefore your appointment, please fill out your hair check-in: a few photos of your natural hair and some quick questions. It helps me prep everything for you.\n\nPlease come with your hair already washed and fully dried.\n\nFrom the same page you can also reschedule, cancel, message me, or let me know if you're running late." },
  receivedReturning: { label: "Request received (returning client)", when: "Sent right after a returning client books. Their last hair check-in is already on file",
    subject: "We got your request! 💗", button: "Manage my appointment",
    body: "Thank you for booking with The Ehiffect again, {first}! I've received your request and I'll get back to you within 24 hours.\n\nService: {service}\nRequested: {when}\nEstimated total: {total}\n\n{squeezeLine}\n\nI still have your hair check-in from last time, so there's nothing to fill out. If anything has changed with your hair since then (length, color, a relaxer or treatment, thinning, a new sensitivity), tap the button below and update it so I can prep for you.\n\nYour appointment isn't confirmed yet. Once it's approved you'll get another email with {nextSteps}." },
  approvedReturning: { label: "Approved (returning client)", when: "When you approve a returning client. Their last hair check-in is already on file",
    subject: "Your Ehiffect appointment is approved! 💗", button: "Manage my appointment",
    body: "Good news, your appointment is approved!\n\nService: {service}\nWhen: {when}\n\n{squeezeLine}\n\n{depositLine}\n\n{payLine}\n\nYour hair check-in from last time is on file. Only update it if something has changed with your hair.\n\nPlease come with your hair already washed and fully dried.\n\nFrom the same page you can also reschedule, cancel, message me, or let me know if you're running late." },
  receivedTakedown: { label: "Request received (takedown)", when: "Sent right after someone books a takedown. No hair check-in needed",
    subject: "We got your takedown request! 💗", button: "Manage my appointment",
    body: "Thank you for booking with The Ehiffect! I've received your takedown request and I'll get back to you within 24 hours.\n\nService: {service}\nRequested: {when}\nEstimated total: {total}\n\n{squeezeLine}\n\nThere's nothing else to fill out. Just remember to wash your install and let it dry completely before you come in.\n\nYour appointment isn't confirmed yet. Once it's approved you'll get another email with {nextSteps}.\n\nNeed to change your date or cancel your request? Use the button below." },
  approvedTakedown: { label: "Approved (takedown)", when: "When you approve a takedown",
    subject: "Your Ehiffect takedown is approved! 💗", button: "Manage my appointment",
    body: "Good news, your takedown is approved!\n\nService: {service}\nWhen: {when}\n\n{squeezeLine}\n\n{depositLine}\n\n{payLine}\n\nPlease wash your install and let it dry completely before you come in.\n\nFrom the same page you can also reschedule, cancel, message me, or let me know if you're running late." },
  deposit: { label: "Deposit received", when: "When you mark a deposit as received",
    subject: "Deposit received, you're all set! 💗", button: "Manage my appointment",
    body: "I received your {deposit} deposit. Your spot on {when} is locked in!\n\n{totalLines}\n\n{payLine}\n\n{checkinLine}" },
  confirmAsk: { label: "Confirm you're coming (model call)", when: "The evening before a model-call appointment",
    subject: "Tomorrow! Tap to confirm you're coming 💗", button: "I'm coming ✓",
    body: "Hi {first}! Your model call appointment is tomorrow, {when}.\n\nPlease tap the button below to confirm you're coming. If something came up, message me from the same page so I can give your spot to the waitlist.\n\nRemember: hair washed and blow-dried, and bring your hair." },
  dayOf: { label: "See you today (address)", when: "The morning of an approved appointment once the deposit is in, if you've set your studio address",
    subject: "See you today! 💗", button: "Get my address",
    body: "Today's the day, {first}! See you {when}.\n\nTap the button below for my address. It's on your appointment page today only, with buttons to copy it or open it in Maps.\n\nPlease come with your hair already washed and fully dried." },
  timeChanged: { label: "Time updated", when: "When you change an approved appointment's date or time",
    subject: "Your Ehiffect appointment time was updated", button: "Manage my appointment",
    body: "Heads up: your appointment has been updated.\n\nService: {service}\nNew time: {when}\n\nIf this time doesn't work for you, use the button below to request a different one or send me a message." },
  denied: { label: "Not approved", when: "When you deny a booking",
    subject: "About your Ehiffect booking request", button: "",
    body: "Thank you so much for requesting {service} on {when}. Unfortunately I'm not able to take that booking.\n\n{depositNote}" },
  cancelled: { label: "Cancelled by you", when: "When you cancel someone's appointment",
    subject: "Your Ehiffect appointment was cancelled", button: "",
    body: "Your {service} on {when} has been cancelled.\n\n{depositNote}" },
  reschedReceived: { label: "Reschedule request received", when: "When a client asks to reschedule",
    subject: "We got your reschedule request", button: "Manage my appointment",
    body: "I got your request to move your appointment.\n\nCurrent: {oldWhen}\nRequested: {newWhen}\n\n{within24Line}\n\nYour current appointment stays on the books until I approve the change." },
  reschedApproved: { label: "Reschedule approved", when: "When you approve a reschedule",
    subject: "Your appointment has been moved", button: "Manage my appointment",
    body: "Your reschedule is approved!\n\nNew time: {newWhen}\n(was {oldWhen})\n\n{depositNote}" },
  reschedDenied: { label: "Reschedule denied", when: "When you deny a reschedule",
    subject: "About your reschedule request", button: "Manage my appointment",
    body: "I wasn't able to move your appointment to {newWhen}, so it's staying on {oldWhen}.\n\nIf you need to talk it through, reply to this email or send me a message from your appointment page." },
  rebook: { label: "Thank you + aftercare + rebook", when: "After an appointment is wrapped up (you can switch it off for any one client in Wrap up)",
    subject: "Thank you, {first}! Your aftercare guide and next steps 💗", button: "See my aftercare guide", button2: "Book my next appointment", button3: "Leave anonymous feedback",
    body: "Thank you so much for coming in, {first}! I loved doing your {service}. 💗\n\nYour {guideTitle} aftercare guide is ready. Tap the first button below to read it any time.\n\n{rebookTiming}\n\nWhen you're ready for your next appointment, tap the second button to book. If you post your hair, tag @ehiffect. I'd love to see it!\n\nI'd also love to hear how your appointment went. The last button opens a quick feedback form. It's anonymous (your name and contact info aren't attached), so please be honest!" },
  reviewAsk: { label: "How did I do? (review request)", when: "2 days after an appointment you wrapped up (switch it off in the Feedback tab)",
    subject: "How's your hair, {first}? 💗", button: "Rate my appointment ★",
    body: "Hi {first}! It's been a couple of days since your {service}, and I'd love to know how it's holding up.\n\nCould you take 30 seconds to rate your appointment? It's anonymous, so please be honest. If you loved it, you can let me share what you said, and it helps other clients find me. 💗\n\nThank you for trusting me with your hair!" },
  rebookInvite: { label: "Invite to rebook", when: "Only when you choose to send it, for someone who cancelled or didn't come",
    subject: "Book a new time with The Ehiffect", button: "Book a new time",
    body: "I'd love to see you again, {first}. Whenever you're ready, you can pick a new time with the button below." },
  clientCancelled: { label: "Client cancelled", when: "When a client cancels from their link",
    subject: "Your Ehiffect appointment is cancelled", button: "",
    body: "Your appointment for {service} on {when} has been cancelled.\n\n{depositNote}" },
  checkin: { label: "Hair check-in request", when: "Only when you choose to send it, to ask for the hair check-in form",
    subject: "Your hair check-in for The Ehiffect 💗", button: "Fill out my hair check-in",
    body: "Before I approve your {service} on {when}, please fill out a quick hair check-in: a few photos of your natural hair and some questions. It helps me prep and give you an accurate price.\n\nTap the button below to open the form. It only takes a couple of minutes. Thank you! 💗" },
  estimate: { label: "Cost estimate", when: "Only when you choose to send it, to give a client a price estimate",
    subject: "Your cost estimate from The Ehiffect", button: "Manage my appointment",
    body: "Here's your estimate for {service}:\n\nEstimated total: {estimate}\n\nThis is an estimate. Your final price depends on your hair and what you end up getting done, and I'll confirm it with you before your appointment." },
  custom: { label: "Custom email", when: "A blank email you write yourself",
    subject: "A note from The Ehiffect", button: "Manage my appointment", body: "" }
};

function getTemplates(){
  let saved = {};
  try{ saved = JSON.parse(PropertiesService.getScriptProperties().getProperty("emailTemplates") || "{}") || {}; }catch(e){}
  const out = {};
  Object.keys(EMAIL_DEFAULTS).forEach(k => {
    const d = EMAIL_DEFAULTS[k], s = saved[k] || {};
    out[k] = { label: d.label, when: d.when, subject: s.subject !== undefined ? s.subject : d.subject,
               body: s.body !== undefined ? s.body : d.body, button: s.button !== undefined ? s.button : d.button,
               button2: s.button2 !== undefined ? s.button2 : d.button2, button3: s.button3 !== undefined ? s.button3 : d.button3, edited: !!saved[k] };
  });
  return out;
}
function saveTemplate(kind, t){
  if(!EMAIL_DEFAULTS[kind]) return false;
  const p = PropertiesService.getScriptProperties();
  let saved = {};
  try{ saved = JSON.parse(p.getProperty("emailTemplates") || "{}") || {}; }catch(e){}
  if(t === null) delete saved[kind];
  else saved[kind] = { subject: clip(t.subject, 200), body: clip(t.body, 4000), button: clip(t.button, 60) };
  p.setProperty("emailTemplates", JSON.stringify(saved));
  return true;
}

// The fill-in values for one client. `extra` can add/override any of them.
// The squeeze-in / priority fee currently in force (your admin price if you set one, otherwise the default).
function squeezeFee_(){
  try{ const o = (cfgGet_("cfg_prices", {}) || {})["fee.squeeze"]; if(o && typeof o.p === "number" && o.p >= 0) return o.p; }catch(e){}
  return 35;
}
function templateVars(b, extra){
  const dep = depositFor_(b), owed = isPaid(b) && !isRefunded(b);
  // the confirmed total: your final total if you set one, otherwise the booking total (null when unknown)
  const fin = hasGrandOverride(b) ? Number(b.grandTotal) : ((b.total !== "" && b.total !== undefined && !isNaN(Number(b.total))) ? Number(b.total) : null);
  const usd = n => "$" + (Math.round(n * 100) % 100 ? n.toFixed(2) : Math.round(n));
  return Object.assign({
    first: firstName(b), name: b.name || "", service: plainService_(b), when: whenText(b), oldWhen: whenText(b), newWhen: whenText(b),
    squeezeLine: isSqueeze(b) ? "This is a priority appointment, so a $" + squeezeFee_() + " priority fee is included in your total." : "",
    total: (b.total !== "" && b.total !== undefined && !isNaN(Number(b.total))) ? "$" + Number(b.total) : "to be confirmed",
    estimate: hasGrandOverride(b) ? "$" + Number(b.grandTotal) : ((b.total !== "" && b.total !== undefined && !isNaN(Number(b.total))) ? "$" + Number(b.total) : "to be confirmed"),
    deposit: "$" + dep, cashtag: CASHTAG, site: SITE_URL,
    depositLine: isPaid(b) ? "Your deposit is already in. Your spot is locked in." : depositLine(dep)
      + (isModel_(b) ? " Please pay it within " + MODEL_DEPOSIT_HOURS + " hours to keep your spot. If it isn't paid by then, your spot goes to the next person on the waitlist." : ""),
    depositNote: owed ? "Your $" + dep + " deposit will be sent back to you." : "",
    checkinLine: readCheckIn(b) ? "" : "If you haven't yet, please fill out your hair check-in so I can prep for you.",
    within24Line: "I'll confirm within 24 hours.",
    // the breakdown in the deposit email: total, minus the deposit, what's left (blank if the total isn't known yet)
    totalLines: (fin === null || isBundle(b) || isConsult(b)) ? "" :
      "Your total: " + usd(fin) + "\nDeposit received: −$" + dep + "\nLeft to pay: " + usd(Math.max(0, fin - dep)),
    // paying for the appointment itself (shown in the approval email; blank for bundle orders and consultations)
    payLine: (isBundle(b) || isConsult(b)) ? "" : "You can pay for your appointment before or after it from your appointment page: " +
      (square_() ? "card, Apple Pay, Google Pay or Afterpay, " : "") + "Cash App, Zelle, or cash in person.",
    nextSteps: isConsult(b) ? "your consultation details" : "your $" + dep + " deposit details",
    guideTitle: AFTERCARE_GUIDES[guideKey_(b)].title, rebookTiming: rebookTiming_(b)
  }, extra || {});
}
function fillTemplate(text, vars){ return String(text || "").replace(/\{(\w+)\}/g, (m, k) => vars[k] !== undefined ? vars[k] : m); }

// What an email would say, for previewing/editing before it's sent.
// Returning clients whose check-in was carried over get the "(returning client)" version of these two emails.
function kindFor_(kind, b){
  if((kind === "received" || kind === "receivedRegular" || kind === "approved") && isTakedown_(b)) return kind === "approved" ? "approvedTakedown" : "receivedTakedown";
  return (kind === "received" || kind === "approved") && isCarriedCheckIn_(b) ? kind + "Returning" : kind;
}
function renderTemplate(kind, b, extra){
  kind = kindFor_(kind, b);
  const t = getTemplates()[kind] || getTemplates().custom, v = templateVars(b, extra);
  return { kind: kind, to: String(b.email || ""), subject: fillTemplate(t.subject, v), body: fillTemplate(t.body, v).replace(/\n[ \t]*(\n[ \t]*)+\n/g, "\n\n").trim(), button: t.button || "" };
}

// Sends one templated email. `override` = { subject, body, button } you edited in the admin site.
function sendTemplate(b, kind, extra, override){
  const r = renderTemplate(kind, b, extra);
  const subject = override && override.subject !== undefined ? override.subject : r.subject;
  const body = override && override.body !== undefined ? override.body : r.body;
  const button = override && override.button !== undefined ? override.button : r.button;
  const paras = String(body).split(/\n\s*\n/).map(p => p.replace(/\s+$/g, "").replace(/^\s+/g, "")).filter(p => p);
  if(!paras.length || !String(subject).trim()) return false;
  const tab = kind === "confirmAsk" ? "confirm" : kind === "checkin" || ((kind === "received" || kind === "receivedRegular" || kind === "approved") && !readCheckIn(b)) ? "checkin" : "";   // open straight on the form
  if(kind === "rebook"){                                                                       // aftercare guide button + rebooking button
    const t = getTemplates().rebook || {};
    return sendClientEmail(b, subject, paras, { buttons: [
      { label: button || "See my aftercare guide", url: guideUrl_(b) },
      { label: t.button2 || "Book my next appointment", url: SITE_URL },
      { label: t.button3 || "Leave anonymous feedback", url: feedbackUrl_(b) } ] });
  }
  if(kind === "reviewAsk") return sendClientEmail(b, subject, paras, { linkLabel: button || "Rate my appointment", url: feedbackUrl_(b) });
  const toSite = ["cancelled", "denied", "clientCancelled", "rebookInvite"].indexOf(kind) !== -1;    // these buttons go to the booking site, not the manage page
  return sendClientEmail(b, subject, paras, button ? { linkLabel: button, tab: tab, url: toSite ? SITE_URL : "" } : { link: false });
}

/* ---------- the emails ---------- */

function depositLine(dep){
  if(square_()) return "To lock in your spot, pay your $" + dep + " deposit from your appointment page (button below): by card, or free with Cash App to " + CASHTAG + ". It comes off your total at your appointment.";
  return "To lock in your spot, send your $" + dep + " deposit to " + CASHTAG + " on Cash App. It comes off your total at your appointment, and you'll get an email as soon as I receive it."; }

function emailRequestReceived(b){
  if(isBundle(b)) return sendClientEmail(b, "We got your bundle request", [
    "Thanks for your bundle request! I'm confirming pricing and shipping timing, and I'll email you your final price and pickup date shortly.",
    "Your order: " + b.serviceLabel], { link: false });
  return sendTemplate(b, isRegularVerified_(b) ? "receivedRegular" : "received");
}

function emailApproved(b, override){
  const dep = depositFor_(b);
  if(!override && isBundle(b)) return sendClientEmail(b, "Your Ehiffect bundle order is confirmed!", [
    "Good news, I'm confirming your bundle order!", "Order: " + b.serviceLabel,
    "I'll email you shortly to confirm your final price and pickup date."], { link: false });
  if(!override && isConsult(b)) return sendClientEmail(b, "Your Ehiffect consultation is confirmed!", [
    "Good news, your consultation is confirmed for " + whenText(b) + ". I'll call you then.",
    "Please pay your $" + dep + " consultation fee from your appointment page (button below): " + (square_() ? "by card, " : "") + "Cash App to " + CASHTAG + ", or Zelle. It counts toward your deposit if you book a service after."]);
  return sendTemplate(b, "approved", null, override);
}

function emailDepositReceived(b, override){
  return sendTemplate(b, "deposit", null, override);
}

function emailTimeChanged(b, override){
  return sendTemplate(b, "timeChanged", null, override);
}

function emailStatusChange(b, status, override){
  if(!override && String(b.statusEmailed) === status) return false;          // already told them
  let ok = false;
  if(status === "denied" || status === "cancelled") ok = sendTemplate(b, status, null, override);
  if(ok){ try{ const sh = getSheet(), cm = getColumns(sh).map; setCell(sh, cm, "statusEmailed", b.row, status); }catch(e){} }
  return ok;
}

/* ---------- what the "Manage my appointment" page can see ---------- */

function manageShape(b, extra){
  const h = hoursUntil(b), ci = readCheckIn(b);
  return Object.assign({
    ok: true, name: firstName(b), service: cleanService(b) + (isSqueeze(b) ? " (priority appointment)" : ""), date: asDate(b.date), time: asTime(b.time), status: b.status,
    total: b.total, depositPaid: isPaid(b), deposit: depositFor_(b), cashtag: CASHTAG, isModel: isModel_(b),
    confirmedAt: String(b.confirmedAt || ""), depositDue: modelDepositDue_(b),
    isBundle: isBundle(b), isConsult: isConsult(b), isTakedown: isTakedown_(b), hoursUntil: h === null ? null : Math.round(h * 10) / 10,
    request: hasRequest(b) ? { date: asDate(b.reqDate), time: asTime(b.reqTime), reason: String(b.reqReason || ""), at: asText(b.reqAt) } : null,
    lateNote: String(b.lateNote || ""), checkIn: ci, checkInAt: asText(b.checkInAt),
    checkInPhotos: b.checkInPhotos ? String(b.checkInPhotos).split("|") : [], thread: readThread(b),
    address: addressShape_(b),   // your address only on the appointment day (see "Your address, shown only on the day")
    pay: (() => { const dep = depositFor_(b), bal = balanceDue_(b);
      return { card: !!square_(), deposit: dep, depositCard: dep + cardFee_(dep), balance: bal, balanceCard: bal > 0 ? Math.round((bal + cardFee_(bal)) * 100) / 100 : 0,
               balancePaid: isTrue(b.balancePaid) }; })()
  }, extra || {});
}

/* ---------- actions from the "Manage my appointment" page ---------- */

function handleManage(body){
  // Just opening the page only reads, so it doesn't wait in line behind your Sheet's background refresh.
  if(String(body.type || "") === "get"){
    const b0 = findByToken(body.token);
    if(!b0) return { ok: false, error: "notfound" };
    if(!((b0.squareDeposit && !isPaid(b0)) || (b0.squareBalance && !isTrue(b0.balancePaid)))) return manageShape(b0);
    // just back from a Square checkout: record a card payment straight away (this part does need the lock)
    return withLock(() => {
      const b = findByToken(body.token) || b0, sheet = getSheet(), cm = getColumns(sheet).map;
      try{ if(syncSquarePaid_(b, sheet, cm)) refreshSoon(); }catch(err){ console.error("square check: " + err); }
      return manageShape(b);
    });
  }
  return withLock(() => {
    const b = findByToken(body.token);
    if(!b) return { ok: false, error: "notfound" };
    const sheet = getSheet(), cm = getColumns(sheet).map;
    const set = (f, v) => { setCell(sheet, cm, f, b.row, v); b[f] = v; };
    const type = String(body.type || "");

    const closed = ["denied", "cancelled", "no-show", "rescheduled"].indexOf(b.status) !== -1;
    if(closed && type !== "message") return manageShape(b, { ok: false, error: "This appointment is " + b.status + ", so it can't be changed here. Send me a message instead." });
    const h = hoursUntil(b), within = h !== null && h < 24;
    if(type === "pay"){
      const kind = body.kind === "balance" ? "balance" : "deposit";
      if(b.status !== "approved") return manageShape(b, { ok: false, error: "You can pay once your appointment is approved. You'll get an email." });
      if(kind === "deposit" && (isPaid(b) || isBundle(b))) return manageShape(b, { ok: false, error: "Your deposit is already in." });
      if(kind === "balance" && (isTrue(b.balancePaid) || !(balanceDue_(b) > 0))) return manageShape(b, { ok: false, error: "There's nothing left to pay online." });
      try{
        const url = payLink_(b, kind);
        return url ? manageShape(b, { payUrl: url }) : manageShape(b, { ok: false, error: "Paying by card isn't available right now. You can use Cash App instead." });
      }catch(err){ return manageShape(b, { ok: false, error: "Couldn't open the card checkout just now. Please try again, or use Cash App." }); }
    }
    const clearReq = () => { ["reqDate", "reqTime", "reqReason", "reqAt"].forEach(f => set(f, "")); set("reqWithin24", false); };

    if(type === "reschedule"){
      const date = formatDateStr(clip(body.date, 10)), time = formatTimeStr(clip(body.time, 5)), reason = clip(body.reason, 600);
      if(!/^\d{2}\/\d{2}\/\d{4}$/.test(date)) return manageShape(b, { ok: false, error: "Pick a new date." });
      if(within && b.status === "approved") return manageShape(b, { ok: false, error: "It's less than 24 hours until your appointment, so changes go through me. Send me a message and I'll sort it out." });
      if(within && !reason) return manageShape(b, { ok: false, error: "Since this is within 24 hours, please explain what's going on." });
      const from = whenText(b), to = whenText({ date: date, time: time });
      if(b.status === "pending"){                                   // not approved yet → just update the request
        set("date", date); set("time", time);
        if(reason) set("notes", (b.notes ? b.notes + " | " : "") + "Changed date: " + reason);
        notifyMe("📅 " + b.name + " changed her requested date", b.name + " changed her pending request from " + from + " to " + to + "." + (reason ? "\n\nNote: " + reason : ""));
        sendClientEmail(b, "Your request was updated", ["Your requested date is now " + to + ".", "I'll get back to you within 24 hours to confirm."]);
        refreshSoon();
        return manageShape(b, { done: "updated" });
      }
      set("reqDate", date); set("reqTime", time); set("reqReason", reason); set("reqAt", nowStamp()); set("reqWithin24", within);
      notifyMe((within ? "🚨 Within 24 hrs — " : "📅 ") + b.name + " wants to reschedule",
        b.name + " (" + b.serviceLabel + ") wants to move from " + from + " to " + to + "." +
        (within ? "\n\nThis is WITHIN 24 HOURS of the appointment." : "") + (reason ? "\n\nReason: " + reason : "") +
        "\n\nApprove or deny it on the Client Updates tab in your Sheet, or on your site dashboard.");
      sendTemplate(b, "reschedReceived", { oldWhen: from, newWhen: to,
        within24Line: within ? "Since this is within 24 hours of your appointment, it most likely won't be approved unless it's an emergency. I'll review what you sent and let you know." : "I'll confirm within 24 hours." });
      refreshSoon();
      return manageShape(b, { done: "reschedule" });
    }

    if(type === "withdrawRequest"){
      if(hasRequest(b)){ clearReq(); notifyMe("📅 " + b.name + " withdrew her reschedule request", b.name + " is keeping her original time: " + whenText(b) + "."); refreshSoon(); }
      return manageShape(b, { done: "withdrawn" });
    }

    if(type === "cancel"){
      const reason = clip(body.reason, 600), dep = depositFor_(b), wasPending = b.status === "pending";
      const when = whenText(b);
      set("status", "cancelled"); set("statusEmailed", "cancelled");
      set("cancelInfo", "Client cancelled " + nowStamp() + (within ? " · WITHIN 24 HRS" : "") + (reason ? " · " + reason : ""));
      if(hasRequest(b)) clearReq();
      let depositNote = "";
      if(!wasPending && isPaid(b)) depositNote = isModel_(b)
        ? "Your $" + dep + " model-call deposit is non-refundable. If this was an emergency, I'll review your note and reach out."
        : within
        ? "Since this was less than 24 hours before your appointment, your $" + dep + " deposit is non-refundable per my policy. If this was an emergency, I'll review your note and reach out."
        : "Since you cancelled more than 24 hours ahead, your $" + dep + " deposit will be refunded.";
      notifyMe("❌ " + b.name + " cancelled" + (within ? " (within 24 hrs)" : ""),
        b.name + " cancelled her " + (wasPending ? "pending request" : "appointment") + " for " + when + " (" + b.serviceLabel + ")." +
        (reason ? "\n\nReason: " + reason : "") + (isPaid(b) ? "\n\nDeposit: paid — " + (within ? "within 24 hrs, so it's yours to keep unless it was an emergency." : "more than 24 hrs ahead, so it should be refunded (tick it on the Denied & Rescheduled tab once sent).") : ""));
      sendTemplate(b, "clientCancelled", { when: when, depositNote: depositNote });
      refreshSoon();
      return manageShape(b, { done: "cancelled" });
    }

    if(type === "confirm"){
      if(!String(b.confirmedAt || "").trim()) set("confirmedAt", nowStamp());
      refreshSoon();
      return manageShape(b, { done: "confirmed" });
    }

    if(type === "late"){
      const mins = clip(body.minutes, 30), note = clip(body.note, 400);
      if(!mins) return manageShape(b, { ok: false, error: "Let me know about how late you'll be." });
      const line = nowStamp() + " — " + mins + (note ? ": " + note : "");
      set("lateNote", (line + (b.lateNote ? "\n" + b.lateNote : "")).slice(0, 2000));
      notifyMe("⏰ " + b.name + " is running late — " + mins, b.name + " (" + whenText(b) + ") says she's running " + mins + "." + (note ? "\n\n" + note : ""));
      refreshSoon();
      return manageShape(b, { done: "late" });
    }

    if(type === "checkin"){
      const answers = {};
      Object.keys(body.answers || {}).slice(0, 20).forEach(k => { answers[clip(k, 80)] = clip(body.answers[k], 500); });
      const urls = savePhotos(photosFromCache(body.photoIds));
      set("checkIn", JSON.stringify(answers)); set("checkInAt", nowStamp());
      if(urls.length) set("checkInPhotos", urls.join("|"));
      const lines = Object.keys(answers).filter(k => answers[k]).map(k => k + ": " + answers[k]);
      notifyMe("📋 Hair check-in from " + b.name, b.name + " (" + whenText(b) + ") filled out her hair check-in:\n\n" + lines.join("\n") +
        (urls.length ? "\n\nPhotos:\n" + urls.join("\n") : "") +
        ((body.photoIds || []).length > urls.length ? "\n\n(" + ((body.photoIds || []).length - urls.length) + " photo(s) failed to upload — ask her to resend.)" : ""));
      refreshSoon();
      return manageShape(b, { done: "checkin" });
    }

    if(type === "message"){
      const text = clip(body.text, 1000);
      if(!text) return manageShape(b, { ok: false, error: "Type a message first." });
      const t = readThread(b); t.push({ from: "client", text: text, at: nowStamp() });
      set("thread", JSON.stringify(t.slice(-50))); set("threadNeedsReply", true);
      notifyMe("💬 New message from " + b.name, b.name + " (" + whenText(b) + "):\n\n" + text + "\n\nReply from the Client Updates tab in your Sheet or from your site dashboard.");
      refreshSoon();
      return manageShape(b, { done: "message" });
    }

    return manageShape(b, { ok: false, error: "unknown action" });
  });
}

/* ---------- your side: approve/deny a reschedule, reply to a message ---------- */

function decideRequest(b, decision, override){
  if(!b || !hasRequest(b)) return false;
  const sheet = getSheet(), cm = getColumns(sheet).map;
  const set = (f, v) => { setCell(sheet, cm, f, b.row, v); b[f] = v; };
  const from = whenText(b), to = whenText({ date: b.reqDate, time: b.reqTime });
  if(decision === "approve"){
    set("date", asDate(b.reqDate)); set("time", asTime(b.reqTime));
    set("rescheduleCount", (Number(b.rescheduleCount) || 0) + 1);   // shown in your admin as "rescheduled N×"
    if(!override || override.send !== false) sendTemplate(b, "reschedApproved", { oldWhen: from, newWhen: to,
      depositNote: isPaid(b) ? "Your deposit carries over to your new time, so you won't pay it twice." : "" }, override);
  }else{
    if(!override || override.send !== false) sendTemplate(b, "reschedDenied", { oldWhen: from, newWhen: to }, override);
  }
  ["reqDate", "reqTime", "reqReason", "reqAt"].forEach(f => set(f, "")); set("reqWithin24", false);
  return true;
}

function replyToClient(b, text){
  text = clip(text, 1000);
  if(!b || !text) return false;
  const sheet = getSheet(), cm = getColumns(sheet).map;
  const t = readThread(b); t.push({ from: "me", text: text, at: nowStamp() });
  setCell(sheet, cm, "thread", b.row, JSON.stringify(t.slice(-50))); b.thread = JSON.stringify(t);
  setCell(sheet, cm, "threadNeedsReply", b.row, false);
  sendClientEmail(b, "New message from The Ehiffect 💬", ["You have a new message about your appointment:", "“" + text + "”"], { linkLabel: "Reply & view messages" });
  return true;
}

// From the website dashboard (passcode-protected).
function handleDecideRequest(body){
  return withLock(() => {
    const b = readBookings().find(x => x.id === body.key);
    if(!decideRequest(b, body.decision === "approve" ? "approve" : "deny")) return { ok: false };
    refreshSoon(); return { ok: true };
  });
}
function handleReply(body){
  return withLock(() => {
    const b = readBookings().find(x => x.id === body.key);
    if(!replyToClient(b, body.text)) return { ok: false };
    refreshSoon(); return { ok: true };
  });
}

/* ================================================================
   CLIENT ACCOUNTS — "My Ehiffect" on the website
   Anyone who has booked with their email signs in with that email + a 6-digit code emailed to them, and stays
   signed in on that phone. Inside: a chat with you, every service they've had, and — only if they're on your
   Regulars list — their kept rate. Chats live in the "Client Chats" tab, accounts in "Client Accounts".
   Only you can delete messages.
   ================================================================ */
const CHAT_SHEET = "Client Chats", ACCT_SHEET = "Client Accounts";
const CHAT_HEAD = ["id", "email", "name", "from", "text", "at", "deleted"];
const ACCT_HEAD = ["email", "name", "phone", "tokens", "created", "lastSeen", "invited", "lastRead", "city", "appInstalled"];
// Where a client books: what they picked in the app, else the city of their latest booking ("" = not known yet).
function clientCity_(a, bs){ if(a && CITIES.indexOf(String(a.city)) !== -1) return String(a.city); const c = (bs || []).slice().reverse().filter(b => CITIES.indexOf(String(b.city)) !== -1)[0]; return c ? String(c.city) : ""; }
function normEmail_(e){ return String(e || "").trim().toLowerCase(); }
function tab_(name, head){
  const sh = getOrCreateSheet(name);
  if(sh.getLastRow() === 0){ sh.appendRow(head); try{ sh.setFrozenRows(1); sh.getRange(1, 1, 1, head.length).setFontWeight("bold"); }catch(e){} }
  const v = sh.getDataRange().getValues(), h = v[0].map(String);
  head.forEach(k => { if(h.indexOf(k) === -1){ h.push(k); sh.getRange(1, h.length).setValue(k); } });
  const rows = v.slice(1).map((r, i) => { const o = { _row: i + 2 }; h.forEach((k, j) => o[k] = r[j] === undefined ? "" : r[j]); return o; });
  return { sh: sh, rows: rows, set: (row, k, val) => sh.getRange(row, h.indexOf(k) + 1).setValue(val), add: o => sh.appendRow(h.map(k => o[k] === undefined ? "" : o[k])) };
}
function clientBookings_(email, all){ const e = normEmail_(email); return e ? (all || readBookings()).filter(b => normEmail_(b.email) === e) : []; }
function acctByToken_(token){
  token = String(token || "");
  if(!/^[a-f0-9]{32,48}$/.test(token)) return null;
  const t = tab_(ACCT_SHEET, ACCT_HEAD);
  const a = t.rows.find(r => String(r.tokens).split("|").indexOf(token) !== -1);
  return a ? { a: a, t: t } : null;
}
// Their kept rate, only when you put them on your Regulars list (matched by phone, then by name).
function regularFor_(name, phone){
  const cfg = regularsConfig_(), pk = phoneKey(phone || ""), nk = normName_(name);
  const hit = cfg.clients.find(c => (pk.length >= 7 && phoneKey(c.phone || "") === pk)) || cfg.clients.find(c => nk && normName_(c.name) === nk);
  return hit ? { name: hit.name, rate: hit.rate !== null ? hit.rate : cfg.rate } : null;
}
// Every message with this client: the new chat plus messages sent on their appointment pages.
function conversation_(email, all){
  const e = normEmail_(email), out = [];
  tab_(CHAT_SHEET, CHAT_HEAD).rows.forEach(r => { if(normEmail_(r.email) === e && !isTrue(r.deleted)) out.push({ id: "c:" + r.id, from: r.from === "me" ? "me" : "client", text: String(r.text), at: asText(r.at) }); });
  clientBookings_(e, all).forEach(b => readThread(b).forEach((m, i) => {
    if(m && !m.deleted) out.push({ id: "b:" + b.id + ":" + i, from: m.from === "me" ? "me" : "client", text: String(m.text || ""), at: String(m.at || ""), about: cleanService(b) + (asDate(b.date) ? " · " + asDate(b.date) : "") });
  }));
  const t = s => { const d = parseSubmitted(String(s)); return d ? d.getTime() : 0; };
  return out.sort((x, y) => t(x.at) - t(y.at));
}
function historyOf_(email, all){
  const paidOf = b => String(b.amountPaid).trim() !== "" && !isNaN(Number(b.amountPaid)) ? Number(b.amountPaid) : (isServiced(b) ? (hasGrandOverride(b) ? Number(b.grandTotal) : Number(b.total)) || 0 : null);
  return clientBookings_(email, all).filter(b => ["approved", "pending"].indexOf(b.status) !== -1 || isServiced(b))
    .map(b => ({ service: cleanService(b), date: asDate(b.date), iso: isoOf(b), time: asTime(b.time), status: b.status, done: isServiced(b) || (b.status === "approved" && isoOf(b) && isoOf(b) < Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd")),
                 total: Number(b.total) || 0, paid: paidOf(b), deposit: isPaid(b) && !isRefunded(b) ? depositFor_(b) : 0, manage: isActive(b) ? manageUrl(b) : "" ,
                 // for the app home's "next appointment" card: what it costs, the deposit, and their hair check-in
                 next: isActive(b) ? nextInfo_(b) : null }))
    .sort((x, y) => String(y.iso).localeCompare(String(x.iso)));
}
function nextInfo_(b){
  const ci = readCheckIn(b), needs = !isBundle(b) && !isConsult(b) && !isTakedown_(b);
  return { total: hasGrandOverride(b) ? Number(b.grandTotal) : (Number(b.total) || 0), depositDue: depositFor_(b), depositPaid: isPaid(b), balance: balanceDue_(b), balancePaid: isTrue(b.balancePaid),
           isConsult: isConsult(b), isBundle: isBundle(b), card: !!square_(),
           checkIn: !needs ? "" : !ci ? "none" : ci[CARRIED_KEY] ? "carried" : "sent", checkInAt: ci && ci[CARRIED_KEY] ? String(ci[CARRIED_KEY]) : asText(b.checkInAt),
           checkInUrl: needs ? manageUrl(b, "checkin") : "" };
}
function acctShape_(a, all){
  const bs = clientBookings_(a.email, all), last = bs[bs.length - 1] || {};
  const name = String(a.name || last.name || ""), phone = String(a.phone || last.phone || "");
  const reg = regularFor_(name, phone);
  return { ok: true, email: a.email, name: name, first: name.split(/\s+/)[0] || "", phone: fmtPhone(phone), regular: reg ? { rate: reg.rate } : null, city: clientCity_(a, bs),
           messages: conversation_(a.email, all), history: historyOf_(a.email, all) };
}

function handleAccount(body){
  const type = String(body.type || "");
  const cache = CacheService.getScriptCache();
  if(type === "code"){                                   // step 1: email a sign-in code
    const email = normEmail_(body.email);
    if(!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return { ok: false, error: "Type the email you booked with." };
    const sends = Number(cache.get("acs_" + email) || 0);
    if(sends >= 5) return { ok: false, error: "Too many codes. Please wait 15 minutes, or DM @ehiffect." };
    const all = readBookings(), bs = clientBookings_(email, all);
    if(!bs.length) return { ok: false, error: "I don't see a booking with that email yet. Use the email from your booking, or book first!" };
    const code = String(Math.floor(100000 + Math.random() * 900000));
    cache.put("acc_" + email, code, 900); cache.put("acs_" + email, String(sends + 1), 900); cache.remove("acf_" + email);
    const b = bs[bs.length - 1];
    sendMail_({ to: email, subject: "Your Ehiffect code: " + code, name: "The Ehiffect", replyTo: NOTIFY_EMAIL,
      body: "Hi " + firstName(b) + ",\n\nYour sign-in code is " + code + "\n\nIt works for 15 minutes. If you didn't ask for it, you can ignore this.\n\nEhi",
      htmlBody: '<div style="font-family:Helvetica,Arial,sans-serif;max-width:520px;margin:0 auto;padding:8px;color:#211A1B;font-size:15px;line-height:1.6"><p style="font-family:Georgia,serif;font-size:24px;margin:0">The Ehiffect</p><p>Hi ' + esc(firstName(b)) + ',</p><p>Your sign-in code is</p><p style="font-size:32px;letter-spacing:.2em;font-weight:bold;margin:6px 0 18px">' + code + '</p><p style="color:#8C7B7E;font-size:13px">It works for 15 minutes. If you didn\'t ask for it, you can ignore this.</p><p>Ehi</p></div>' });
    return { ok: true };
  }
  if(type === "verify"){                                 // step 2: code in, long-lived sign-in out
    const email = normEmail_(body.email), want = cache.get("acc_" + email), fails = Number(cache.get("acf_" + email) || 0);
    if(fails >= 6){ cache.remove("acc_" + email); return { ok: false, error: "Too many wrong tries. Ask for a new code." }; }
    if(!want || !sameText_(want, String(body.code || "").replace(/\D/g, ""))){ cache.put("acf_" + email, String(fails + 1), 900); return { ok: false, error: "That code didn't match. Check your email and try again." }; }
    cache.remove("acc_" + email); cache.remove("acf_" + email);
    return withLock(() => {
      const all = readBookings(), t = tab_(ACCT_SHEET, ACCT_HEAD), token = newToken_();
      let a = t.rows.find(r => normEmail_(r.email) === email);
      const last = clientBookings_(email, all).slice(-1)[0] || {};
      if(a){ const toks = String(a.tokens || "").split("|").filter(Boolean).slice(-4).concat(token).join("|"); t.set(a._row, "tokens", toks); t.set(a._row, "lastSeen", nowStamp()); a.tokens = toks; }
      else { a = { email: email, name: last.name || "", phone: fmtPhone(last.phone || ""), tokens: token, created: nowStamp(), lastSeen: nowStamp(), invited: "", lastRead: "" }; t.add(a); }
      return Object.assign(acctShape_(a, all), { token: token });
    });
  }
  const hit = acctByToken_(body.token);
  if(!hit) return { ok: false, error: "signedout" };
  const a = hit.a;
  if(type === "get"){ try{ hit.t.set(a._row, "lastSeen", nowStamp()); }catch(e){} return acctShape_(a); }
  if(type === "send"){
    const text = clip(body.text, 1000);
    if(!text) return { ok: false, error: "Type a message first." };
    return withLock(() => {
      const all = readBookings(), sh = acctShape_(a, all);
      tab_(CHAT_SHEET, CHAT_HEAD).add({ id: "m" + Date.now() + Math.floor(Math.random() * 1000), email: normEmail_(a.email), name: sh.name, from: "client", text: text, at: nowStamp(), deleted: false });
      notifyMe("💬 " + (sh.first || "A client") + " messaged you", sh.name + " (" + a.email + "):\n\n" + text + "\n\nReply in your admin → Chats.");
      refreshSoon();
      return acctShape_(a, all);
    });
  }
  if(type === "installed"){                             // opened from their home screen while signed in: they have the app
    if(!String(a.appInstalled || "").trim()){ hit.t.set(a._row, "appInstalled", nowStamp()); a.appInstalled = nowStamp(); }
    return { ok: true };
  }
  if(type === "city"){                                  // "I usually book in…", so your city emails reach the right people
    const city = CITIES.indexOf(body.city) !== -1 ? body.city : "";
    hit.t.set(a._row, "city", city); a.city = city;
    return acctShape_(a);
  }
  if(type === "unsend"){                                // their own chat message, only for 15 minutes after sending
    const id = String(body.id || "").replace(/^c:/, ""), sentAt = Number(id.slice(1, 14));
    if(!(Date.now() - sentAt < 15 * 60 * 1000)) return { ok: false, error: "Messages can only be unsent for 15 minutes." };
    return withLock(() => {
      const t = tab_(CHAT_SHEET, CHAT_HEAD), r = t.rows.find(x => String(x.id) === id && x.from === "client" && normEmail_(x.email) === normEmail_(a.email));
      if(!r) return { ok: false, error: "Couldn't find that message." };
      t.set(r._row, "deleted", true);
      return acctShape_(a);
    });
  }
  if(type === "signout"){
    const toks = String(a.tokens || "").split("|").filter(x => x && x !== String(body.token)).join("|");
    hit.t.set(a._row, "tokens", toks); return { ok: true };
  }
  return { ok: false, error: "unknown" };
}

/* ---------- your side (admin → Chats) ---------- */
// One row per client you've talked with, newest first.
function chatList_(all){
  all = all || readBookings();
  const accts = {}; tab_(ACCT_SHEET, ACCT_HEAD).rows.forEach(r => { accts[normEmail_(r.email)] = r; });
  const by = {};
  const t = s => { const d = parseSubmitted(String(s)); return d ? d.getTime() : 0; };
  const put = (email, name, m) => {
    const e = normEmail_(email); if(!e) return;
    const c = by[e] || (by[e] = { email: e, name: name || "", last: null, unread: false, count: 0 });
    if(name && !c.name) c.name = name;
    c.count++;
    if(!c.last || t(m.at) >= t(c.last.at)) c.last = m;
  };
  tab_(CHAT_SHEET, CHAT_HEAD).rows.forEach(r => { if(!isTrue(r.deleted)) put(r.email, r.name, { from: r.from, text: String(r.text), at: asText(r.at) }); });
  all.forEach(b => { if(b.email) readThread(b).forEach(m => { if(m && !m.deleted) put(b.email, b.name, { from: m.from, text: String(m.text || ""), at: String(m.at || "") }); }); });
  return Object.keys(by).map(e => {
    const c = by[e], a = accts[e];
    c.unread = !!(c.last && c.last.from !== "me" && (!a || t(c.last.at) > t(a.lastRead)));
    c.hasAccount = !!(a && String(a.tokens || "").trim());
    c.lastAt = c.last ? c.last.at : ""; c.lastText = c.last ? (c.last.from === "me" ? "You: " : "") + c.last.text.slice(0, 120) : "";
    delete c.last; return c;
  }).sort((x, y) => t(y.lastAt) - t(x.lastAt));
}
function markChatRead_(email){
  const t = tab_(ACCT_SHEET, ACCT_HEAD), e = normEmail_(email);
  const a = t.rows.find(r => normEmail_(r.email) === e);
  if(a) t.set(a._row, "lastRead", nowStamp());
  else t.add({ email: e, created: nowStamp(), lastRead: nowStamp() });
}
function adminChat_(action, body){
  const email = normEmail_(body.email);
  if(action === "chatList") return { ok: true, chats: chatList_() };
  // chatGet: no lock, so opening a chat never waits behind the Sheet's background refresh
  if(action === "chatGet"){ if(!email) return { ok: false }; try{ markChatRead_(email); }catch(e){} const all = readBookings(); return { ok: true, email: email, messages: conversation_(email, all), history: historyOf_(email, all), name: (clientBookings_(email, all).slice(-1)[0] || {}).name || "" }; }
  if(action === "chatSend"){
    const text = clip(body.text, 1000);
    if(!email || !text) return { ok: false, error: "Write a message first." };
    return withLock(() => {
      const all = readBookings(), bs = clientBookings_(email, all), last = bs[bs.length - 1];
      if(!last) return { ok: false, error: "No booking with that email." };
      tab_(CHAT_SHEET, CHAT_HEAD).add({ id: "m" + Date.now() + Math.floor(Math.random() * 1000), email: email, name: last.name, from: "me", text: text, at: nowStamp(), deleted: false });
      markChatRead_(email);
      bs.forEach(b => { if(isTrue(b.threadNeedsReply)){ const sheet = getSheet(); setCell(sheet, getColumns(sheet).map, "threadNeedsReply", b.row, false); } });
      sendClientEmail(last, "New message from Ehi 💬", ["You have a new message:", "“" + text + "”", "Reply in My Ehiffect on the website (sign in with this email). Tip: add it to your home screen so I'm one tap away."],
        { url: SITE_URL + "#me", linkLabel: "Open my messages" });
      refreshSoon();
      return { ok: true, messages: conversation_(email, all) };
    });
  }
  if(action === "chatDelete"){                            // gone for both of you
    const id = String(body.id || "");
    return withLock(() => {
      if(id.indexOf("c:") === 0){
        const t = tab_(CHAT_SHEET, CHAT_HEAD), r = t.rows.find(x => String(x.id) === id.slice(2));
        if(r) t.set(r._row, "deleted", true);
      }else if(id.indexOf("b:") === 0){
        const parts = id.split(":"), i = Number(parts.pop()), key = parts.slice(1).join(":");
        const b = readBookings().find(x => x.id === key);
        if(b){ const th = readThread(b); if(th[i]){ th[i].deleted = true; const sheet = getSheet(); setCell(sheet, getColumns(sheet).map, "thread", b.row, JSON.stringify(th)); } }
      }
      return { ok: true, messages: conversation_(email) };
    });
  }
  if(action === "inviteList"){                            // returning clients you could invite to the app
    const all = readBookings(), t = tab_(ACCT_SHEET, ACCT_HEAD), accts = {};
    t.rows.forEach(r => { accts[normEmail_(r.email)] = r; });
    const by = {};
    all.forEach(b => {
      const e = normEmail_(b.email); if(!e || !(b.status === "approved" || isServiced(b))) return;
      const c = by[e] || (by[e] = { email: e, name: b.name, visits: 0, lastIso: "" });
      c.visits++; c.name = b.name || c.name; if(isoOf(b) > c.lastIso) c.lastIso = isoOf(b);
    });
    return { ok: true, clients: Object.keys(by).map(e => Object.assign(by[e], {
      regular: !!regularFor_(by[e].name, ""), city: clientCity_(accts[e], clientBookings_(e, all)), invited: String((accts[e] || {}).invited || ""), app: String((accts[e] || {}).appInstalled || "").trim().split(" ")[0], signedUp: !!(accts[e] && String(accts[e].tokens || "").trim()) }))
      .sort((x, y) => y.lastIso.localeCompare(x.lastIso)) };
  }
  if(action === "inviteSend"){
    const list = (body.emails || []).map(normEmail_).filter(Boolean).slice(0, 80);
    return withLock(() => {
      const all = readBookings(), t = tab_(ACCT_SHEET, ACCT_HEAD);
      let sent = 0;
      list.forEach(e => {
        const bs = clientBookings_(e, all), last = bs[bs.length - 1]; if(!last) return;
        const reg = regularFor_(last.name, last.phone);
        const custom = clip(body.message, 4000);           // your own words from admin (the "Email your clients" draft)
        const paras = custom ? custom.split(/\n\s*\n/).map(p => p.trim()).filter(Boolean).concat(reg ? ["★ You're one of my regulars, so your regular rate is applied automatically when you're signed in."] : []) : [
          "I made booking with me easier. Open the link below, sign in with this email, and you'll have:",
          "💬 a chat with me, right in the app\n🗓 every service you've had with me\n" + (reg ? "★ your regular rate, already applied\n" : "") + "📲 one-tap booking from your home screen",
          "Tap the button below. It shows you how to add me to your home screen in about 10 seconds (iPhone or Android), then sign in with this email."
        ];
        const ok = sendClientEmail(last, clip(body.subject, 120) || "Ehiffect is on your phone now 💗", paras, (CITIES.indexOf(body.city) !== -1 ? { url: SITE_URL + "#city=" + encodeURIComponent(body.city), linkLabel: "Book in " + body.city } : { url: SITE_URL + "#app", linkLabel: "Add the app" }));
        if(ok){
          sent++;
          const a = t.rows.find(r => normEmail_(r.email) === e);
          if(a) t.set(a._row, "invited", nowStamp());
          else { const n = { email: e, name: last.name, phone: fmtPhone(last.phone || ""), created: nowStamp(), invited: nowStamp() }; t.add(n); t.rows.push(Object.assign({ _row: t.sh.getLastRow() }, n)); }
        }
      });
      return { ok: true, sent: sent };
    });
  }
  return { ok: false, error: "unknown action" };
}

/* ---------- the "Client Updates" tab ---------- */

const UPD_HEAD = 3, UPD_ACT = 6, UPD_SEND = 7, UPD_KIND = 8, UPD_ID = 9;

function writeUpdatesSheet(all){
  const sheet = getOrCreateSheet("Client Updates");
  const f = sheet.getFilter(); if(f) f.remove();
  sheet.setFrozenRows(0);
  sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns()).breakApart();
  sheet.clear();
  sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns()).clearDataValidations();
  sheet.setHiddenGridlines(true);

  const today = new Date(); today.setHours(0, 0, 0, 0);
  const upcoming = b => { const d = parseDay(b); return !d || d >= today; };
  const recent = (stamp, days) => { const t = parseSubmitted(String(stamp).trim()); return t && (Date.now() - t.getTime()) < days * 864e5; };
  const rows = [];   // [type, client, appt, details, sent, action, send, kind, id, style]

  all.filter(b => hasRequest(b) && isActive(b)).forEach(b => rows.push([
    isTrue(b.reqWithin24) ? "🚨 Reschedule (within 24 hrs)" : "📅 Reschedule", b.name, whenOf(b),
    "Wants: " + whenText({ date: b.reqDate, time: b.reqTime }) + (b.reqReason ? "\nReason: " + b.reqReason : ""),
    asText(b.reqAt), "", false, "req", b.id, "req"]));

  all.filter(b => readThread(b).length && (upcoming(b) || isTrue(b.threadNeedsReply))).sort((a, c) => (isTrue(c.threadNeedsReply) ? 1 : 0) - (isTrue(a.threadNeedsReply) ? 1 : 0)).forEach(b => {
    const t = readThread(b), last = t[t.length - 1];
    rows.push([isTrue(b.threadNeedsReply) ? "💬 Message — needs reply" : "💬 Messages", b.name, whenOf(b),
      t.slice(-4).map(m => (m.from === "me" ? "You: " : firstName(b) + ": ") + m.text).join("\n"),
      last ? last.at : "", "", false, "msg", b.id, isTrue(b.threadNeedsReply) ? "msg" : "done"]);
  });

  all.filter(b => b.lateNote && isActive(b) && upcoming(b)).forEach(b => rows.push(["⏰ Running late", b.name, whenOf(b), String(b.lateNote).split("\n").slice(0, 3).join("\n"), String(b.lateNote).split(" — ")[0], "", false, "late", b.id, "late"]));

  all.filter(b => b.checkIn && isActive(b) && upcoming(b)).forEach(b => {
    const ci = readCheckIn(b) || {};
    const photos = b.checkInPhotos ? String(b.checkInPhotos).split("|") : [];
    rows.push(["📋 Hair check-in", b.name, whenOf(b),
      Object.keys(ci).filter(k => ci[k]).map(k => k + ": " + ci[k]).join("\n") + (photos.length ? "\nPhotos: " + photos.join("  ") : ""),
      asText(b.checkInAt), "", false, "checkin", b.id, "done"]);
  });

  all.filter(b => b.status === "cancelled" && /^Client cancelled/.test(String(b.cancelInfo)) && recent(String(b.cancelInfo).replace(/^Client cancelled /, "").split(" · ")[0], 14))
     .forEach(b => rows.push(["❌ Cancelled by client", b.name, whenOf(b), String(b.cancelInfo).replace(/^Client cancelled [^·]*(· )?/, "") || "—" , String(b.cancelInfo).replace(/^Client cancelled /, "").split(" · ")[0], "", false, "cancel", b.id, "done"]));

  const needs = rows.filter(r => r[9] === "req" || r[9] === "msg").length;
  const W = UPD_ID;
  sheet.getRange(1, 1, 1, W - 2).merge().setValue("Client Updates" + (needs ? "  —  " + needs + " need you" : "  —  all caught up ✓"))
       .setBackground(COLORS.ink).setFontColor(COLORS.cream).setFontFamily("Cormorant Garamond").setFontSize(24).setFontWeight("bold").setVerticalAlignment("middle");
  sheet.getRange(2, 1, 1, W - 2).merge()
       .setValue("Reschedule requests: pick approve or deny in \"Your move\" — the client is emailed automatically.  Messages: type your reply in \"Your move\", then tick \"Send\".")
       .setBackground(COLORS.cream).setFontColor(COLORS.muted).setFontSize(9).setWrap(true).setVerticalAlignment("middle");
  sheet.setRowHeight(1, 46); sheet.setRowHeight(2, 34);
  const headers = ["What", "Client", "Appointment", "Details", "Sent", "Your move", "Send", "kind", "id"];
  sheet.getRange(UPD_HEAD, 1, 1, W).setValues([headers]);
  styleHeaderRow(sheet.getRange(UPD_HEAD, 1, 1, W - 2));
  sheet.setRowHeight(UPD_HEAD, 32);
  sheet.setFrozenRows(UPD_HEAD);

  if(rows.length){
    const n = rows.length, first = UPD_HEAD + 1;
    sheet.getRange(first, 1, n, W).setNumberFormat("@");
    sheet.getRange(first, UPD_SEND, n, 1).setNumberFormat("General");
    sheet.getRange(first, 1, n, W).setValues(rows.map(r => r.slice(0, W)));
    sheet.getRange(first, 1, n, W).setFontSize(10).setVerticalAlignment("top").setWrap(true)
         .setBackgrounds(rows.map((r, i) => new Array(W).fill(i % 2 ? COLORS.cream : "#FFFFFF")));
    sheet.getRange(first, 1, n, 2).setFontWeight("bold");
    rows.forEach((r, i) => {
      const row = first + i;
      if(r[7] === "req"){
        sheet.getRange(row, UPD_ACT).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["approve", "deny"], true).setAllowInvalid(false).build())
             .setBackground(COLORS.alertBg).setFontWeight("bold");
        sheet.getRange(row, 1).setFontColor(isTrue((all.find(b => b.id === r[8]) || {}).reqWithin24) ? COLORS.alertText : COLORS.ink);
      }else if(r[7] === "msg"){
        sheet.getRange(row, UPD_ACT).setBackground(r[9] === "msg" ? COLORS.alertBg : COLORS.blush);
        sheet.getRange(row, UPD_SEND).insertCheckboxes();
      }else{
        sheet.getRange(row, UPD_ACT, 1, 2).setBackground(COLORS.grey);
      }
      if(r[9] === "late") sheet.getRange(row, 1).setFontColor("#7A5C14");
    });
  }else{
    sheet.getRange(UPD_HEAD + 1, 1).setValue("Nothing new from clients right now.").setFontColor(COLORS.muted).setFontStyle("italic");
  }
  [170, 140, 150, 380, 140, 220, 60, 40, 40].forEach((w, i) => sheet.setColumnWidth(i + 1, w));
  sheet.hideColumns(UPD_KIND, 2);
  sheet.setTabColor(needs ? "#C9716F" : COLORS.pink);
}

function handleUpdatesEdit(sheet, row, col){
  if(row <= UPD_HEAD || (col !== UPD_ACT && col !== UPD_SEND)) return;
  const kind = String(sheet.getRange(row, UPD_KIND).getValue()), id = String(sheet.getRange(row, UPD_ID).getValue());
  const b = readBookings().find(x => x.id === id);
  if(!b) return;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if(kind === "req" && col === UPD_ACT){
    const d = String(sheet.getRange(row, UPD_ACT).getValue()).trim();
    if(d !== "approve" && d !== "deny") return;
    decideRequest(b, d);
    refreshViews();
    ss.toast(d === "approve" ? "Moved " + firstName(b) + "'s appointment and emailed her." : "Kept " + firstName(b) + "'s original time and emailed her.", "Ehiffect", 6);
  }
  if(kind === "msg" && col === UPD_SEND && sheet.getRange(row, UPD_SEND).getValue() === true){
    const text = String(sheet.getRange(row, UPD_ACT).getValue()).trim();
    if(!text){ sheet.getRange(row, UPD_SEND).setValue(false); ss.toast("Type your reply in \"Your move\" first.", "Ehiffect", 5); return; }
    replyToClient(b, text);
    refreshViews();
    ss.toast("Reply sent to " + firstName(b) + ".", "Ehiffect", 5);
  }
}


/* ================================================================
   ADMIN SITE (admin.html) — every call here needs your dashboard passcode
   ================================================================ */

function isoOf(b){
  const d = parseDay(b); if(!d) return "";
  return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0");
}
function ensureToken(b){
  if(b.manageToken) return;
  b.manageToken = newToken_();
  const sh = getSheet(), cm = getColumns(sh).map; setCell(sh, cm, "manageToken", b.row, b.manageToken);
}

// Everything the admin site shows about one booking.
function adminBooking(b, settings){
  return Object.assign(toWebsiteShape(b, settings), {
    row: b.row, city: String(b.city || ""), kitPacked: isPacked(b), shipped: isShipped(b), serviced: isServiced(b), servicedOn: asDate(b.servicedOn) || String(b.servicedOn || ""),
    amountPaid: String(b.amountPaid) === "" ? "" : Number(b.amountPaid), grandTotal: String(b.grandTotal) === "" ? "" : Number(b.grandTotal),
    rebookEmailed: isTrue(b.rebookEmailed) ? "sent" : String(b.rebookEmailed || ""), lastEmail: String(b.lastEmail || ""), emailLog: String(b.emailLog || "").split("\n").filter(Boolean), checkInAt: asText(b.checkInAt), hairOrdered: isHairOrdered(b), hairOrderedOn: String(b.hairOrderedOn || ""),
    needsHair: needsHairFromMe(b), hairDetails: hairDetails(b), isConsult: isConsult(b), dateIso: isoOf(b), timeMin: parseMinutes(b),
    approvalEmailed: isTrue(b.approvalEmailed), depositEmailed: isTrue(b.depositEmailed),
    tip: String(b.tip) === "" ? "" : Number(b.tip), hairCost: String(b.hairCost) === "" ? "" : Number(b.hairCost), source: String(b.source || ""),
    isSqueeze: isSqueeze(b), service: cleanService(b), contentOk: String(b.contentOk || ""),
    regular: String(b.regular || ""), regularRate: String(b.regularRate || ""),
    balancePaid: isTrue(b.balancePaid), paidOnline: String(b.paidOnline || ""),
    rescheduleCount: Number(b.rescheduleCount) || 0,
    modelStyle: isModel_(b) ? modelStyle_(b) : "", approvedAt: String(b.approvedAt || ""), confirmedAt: String(b.confirmedAt || ""),
    confirmEmailed: isTrue(b.confirmEmailed), depositDue: modelDepositDue_(b)
  });
}

// Days off you block from the admin site (on top of any written into the website code).
function getDaysOff(){
  try{ const v = JSON.parse(PropertiesService.getScriptProperties().getProperty("daysOff") || "[]"); return Array.isArray(v) ? v : []; }catch(e){ return []; }
}
function setDaysOff(list){
  const ok = s => /^\d{4}-\d{2}-\d{2}$/.test(s);
  const clean = (list || []).slice(0, 300).map(d => ({ start: clip(d.start, 10), end: clip(d.end || d.start, 10), note: clip(d.note, 80), squeeze: d.squeeze === true }))
    .filter(d => ok(d.start) && ok(d.end)).map(d => d.end < d.start ? { start: d.end, end: d.start, note: d.note, squeeze: d.squeeze } : d)
    .sort((a, c) => a.start < c.start ? -1 : 1);
  PropertiesService.getScriptProperties().setProperty("daysOff", JSON.stringify(clean));
  return clean;
}

// Fields you can change from the admin site, and how each is cleaned up before it's saved.
const ADMIN_EDITABLE = {
  name: "text", phone: "phone", ig: "text", email: "text", date: "date", time: "time", serviceLabel: "text", total: "num", notes: "text",
  status: "status", depositPaid: "bool", depositRefunded: "bool", serviced: "bool", amountPaid: "num", grandTotal: "num",
  kitPacked: "bool", shipped: "bool", hairOrdered: "bool", tip: "num", hairCost: "num", ig: "text"
};
function normalizeChanges(ch){
  const out = {};
  Object.keys(ch || {}).forEach(f => {
    const kind = ADMIN_EDITABLE[f]; if(!kind) return;
    let v = ch[f];
    if(kind === "date") v = /^\d{4}-\d{2}-\d{2}$/.test(String(v)) ? formatDateStr(v) : clip(v, 10);
    else if(kind === "time") v = /^\d{1,2}:\d{2}$/.test(String(v)) ? formatTimeStr(v) : clip(v, 10);
    else if(kind === "bool") v = v === true || v === "true";
    else if(kind === "num") v = (v === "" || v === null || isNaN(Number(v))) ? "" : Number(v);
    else if(kind === "status"){ if(VALID_STATUSES.indexOf(v) === -1) return; }
    else if(kind === "phone") v = fmtPhone(clip(v, 30));
    else v = clip(v, f === "notes" ? 2000 : 300);
    out[f] = v;
  });
  return out;
}

function adminData(){
  const all = readBookings();
  if(ensureTokens(all)) all.splice(0, all.length, ...readBookings());
  const settings = getSettings();
  const visits = {}; all.forEach(b => { if(b.status === "approved"){ const k = phoneKey(b.phone); if(k) visits[k] = (visits[k] || 0) + 1; } });
  return { ok: true, regulars: regularsAdmin_(), bookings: all.map(b => Object.assign(adminBooking(b, settings), { priorVisits: Math.max(0, (visits[phoneKey(b.phone)] || 0) - (b.status === "approved" ? 1 : 0)) })), templates: getTemplates(), daysOff: getDaysOff(), version: API_VERSION, mailErrors: mailErrors_(), calendar: calendarInfo_(), builtinDeals: BUILTIN_DEALS, defaultHours: DEFAULT_HOURS, defaultLatest: "19:00", guides: AFTERCARE_GUIDES,
           config: getSiteConfig_(), catalog: PRICE_CATALOG.map(r => ({ id: r[0], group: r[1], label: r[2], price: r[3], was: r[4] || 0 })),
           inquiries: readInquiries_().filter(q => q.status !== "done").reverse().slice(0, 40),
           feedback: readFeedback_().reverse().slice(0, 200), feedbackUrl: feedbackUrl_(), chats: (() => { try{ return chatList_(all); }catch(e){ return []; } })(),
           settings: settings, cashtag: CASHTAG, siteUrl: SITE_URL };
}

// What an email will say — shown to you so you can edit it (or skip it) before anything is sent.
function emailDraft(body){
  const b0 = readBookings().find(x => x.id === body.key);
  if(!b0) return { ok: false, error: "Booking not found" };
  const b = Object.assign({}, b0, normalizeChanges(body.changes));
  let extra = null;
  if(body.kind === "reschedApproved" || body.kind === "reschedDenied")
    extra = { oldWhen: whenText(b0), newWhen: whenText({ date: b0.reqDate, time: b0.reqTime }),
              depositNote: isPaid(b0) ? "Your deposit carries over to your new time, so you won't pay it twice." : "" };
  return Object.assign({ ok: true }, renderTemplate(body.kind, b, extra));
}

// Save changes to one booking, then send the email you approved (if any).
function handleAdminAct(body){
  return withLock(() => {
    const b = readBookings().find(x => x.id === body.key);
    if(!b) return { ok: false, error: "Booking not found" };
    const sheet = getSheet(), cm = getColumns(sheet).map;
    const set = (f, v) => { setCell(sheet, cm, f, b.row, v); b[f] = v; };
    const ch = normalizeChanges(body.changes);
    Object.keys(ch).forEach(f => {
      const v = ch[f];
      if(f === "status" && v === "approved" && b.status !== "approved"){ set("status", v); applyApproval(sheet, cm, b.row); return; }
      if(f === "serviced") stampServiced(sheet, cm, b.row, v);                    // (the rebooking email is sent below, once everything is saved)
      if(f === "hairOrdered" && v !== isHairOrdered(b)) set("hairOrderedOn", v ? nowStamp() : "");
      set(f, v);
    });

    const em = body.email || null;
    const ov = em ? { subject: em.subject, body: em.body, button: em.button, send: em.send !== false } : null;
    let emailed = false;
    if(body.request === "approve" || body.request === "deny"){
      decideRequest(b, body.request, ov);
      emailed = !!(ov && ov.send);
    }else if(em && em.send && em.kind){
      ensureToken(b);
      if(em.kind === "approved"){ emailed = emailApproved(b, ov); if(emailed) set("approvalEmailed", true); }
      else if(em.kind === "denied" || em.kind === "cancelled") emailed = emailStatusChange(b, em.kind, ov);
      else if(em.kind === "deposit"){ emailed = emailDepositReceived(b, ov); if(emailed) set("depositEmailed", true); }
      else{ emailed = sendTemplate(b, em.kind, null, ov); if(emailed && em.kind === "rebook") set("rebookEmailed", true); }
    }
    if(ch.depositPaid === true && em && em.kind === "deposit" && !em.send) set("depositEmailed", true);   // you chose not to email

    if(ch.serviced === true && String(b.rebookEmailed || "").trim() === ""){  // wrapped up → thank-you + aftercare + rebook, unless you unticked it
      if(body.rebook === false) set("rebookEmailed", "skipped");
      else{ const fresh = readBookings().find(x => x.id === b.id); if(fresh && maybeSendRebook_(fresh)) emailed = true; }
    }
    refreshSoon();                                   // tabs + calendar catch up in a few seconds; don't make the phone wait for it
    return { ok: true, emailed: emailed, booking: adminBooking(readBookings().find(x => x.id === body.key), getSettings()) };
  });
}

// Permanently removes a booking from Bookings (and its calendar events). A copy is kept in the
// "Deleted bookings" tab first, so a mistake can be undone by hand.
function handleAdminDelete(body){
  return withLock(() => {
    const b = readBookings().find(x => x.id === body.key);
    if(!b) return { ok: false, error: "Booking not found" };
    const sheet = getSheet();
    const arch = getOrCreateSheet("Deleted bookings");
    if(arch.getLastRow() === 0){
      arch.getRange(1, 1, 1, 8).setValues([["deletedAt", "name", "phone", "email", "date", "time", "service", "everything (JSON)"]]);
      styleHeaderRow(arch.getRange(1, 1, 1, 8)); arch.setFrozenRows(1); arch.setTabColor(COLORS.muted);
    }
    const all = {}; HEADERS.forEach(f => { all[f] = b[f]; });
    arch.appendRow([formatTimestamp(Date.now()), b.name, String(b.phone), b.email, asDate(b.date), asTime(b.time), b.serviceLabel, JSON.stringify(all)]);
    try{                                                         // take its events off the calendar
      const cal = calendarId_() ? CalendarApp.getCalendarById(calendarId_()) : CalendarApp.getDefaultCalendar();
      String(b.calendarEvent || "").split("|").forEach((id, i) => { if(i !== 1 && id){ try{ const ev = cal.getEventById(id); if(ev) ev.deleteEvent(); }catch(e){} } });
    }catch(e){}
    sheet.deleteRow(b.row);
    refreshSoon();
    return { ok: true };
  });
}

// ---- Questions people send from the website ("Inquiries" tab) ----
const INQUIRY_HEADERS = ["id", "receivedAt", "name", "phone", "email", "message", "appointment", "status"];
function inquirySheet_(){
  const sh = getOrCreateSheet("Inquiries");
  if(sh.getLastRow() === 0){
    sh.getRange(1, 1, 1, INQUIRY_HEADERS.length).setValues([INQUIRY_HEADERS]);
    styleHeaderRow(sh.getRange(1, 1, 1, INQUIRY_HEADERS.length)); sh.setFrozenRows(1); sh.setTabColor(COLORS.pink);
    [150, 140, 140, 120, 190, 380, 160, 80].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  }
  return sh;
}
function readInquiries_(){
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Inquiries");
  if(!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, INQUIRY_HEADERS.length).getValues().map((r, i) => ({
    row: i + 2, id: String(r[0]), at: asText(r[1]), name: String(r[2]), phone: String(r[3]), email: String(r[4]),
    message: String(r[5]), appointment: String(r[6]), status: String(r[7] || "new")
  })).filter(q => q.id);
}
function handleInquiry(body){
  if(body.website) return { ok: true };                          // hidden field only bots fill in
  const name = clip(body.name, 80).trim(), phone = clip(body.phone, 30).trim(), email = clip(body.email, 120).trim();
  const message = clip(body.message, 1200).trim(), appt = clip(body.appointment, 80).trim();
  const emailOk = /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email);
  if(!name || message.length < 3) return { ok: false, error: "Add your name and your question." };
  if(!emailOk && phone.replace(/\D/g, "").length < 10) return { ok: false, error: "Add an email or phone number so I can reply." };
  const cache = CacheService.getScriptCache();                   // flood protection: 20 an hour overall, 1 a minute per person
  const hourly = Number(cache.get("inq_hour") || 0);
  if(hourly >= 20) return { ok: false, error: "Lots of messages right now — please DM @ehiffect on Instagram." };
  const who = "inq_" + (emailOk ? email.toLowerCase() : phone.replace(/\D/g, ""));
  if(cache.get(who)) return { ok: true };
  cache.put(who, "1", 60); cache.put("inq_hour", String(hourly + 1), 3600);
  const id = "q_" + Date.now() + "_" + Math.floor(Math.random() * 1000);
  inquirySheet_().appendRow([id, formatTimestamp(Date.now()), name, phone, email, message, appt, "new"]);
  sendMail_({
    to: BUSINESS_EMAIL, replyTo: emailOk ? email : BUSINESS_EMAIL,
    subject: "💬 Question from " + name,
    body: name + " sent a question from your website:\n\n\"" + message + "\"\n\n" +
          (appt ? "About: " + appt + "\n" : "") + (phone ? "Phone: " + phone + "\n" : "") + (email ? "Email: " + email + "\n" : "") +
          (emailOk ? "\nHit reply to answer her directly." : "\nShe left a phone number only — text her back.")
  });
  return { ok: true };
}
function handleInquiryDone(body){
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Inquiries");
  if(!sh) return { ok: false };
  const q = readInquiries_().find(x => x.id === body.id);
  if(!q) return { ok: false };
  sh.getRange(q.row, INQUIRY_HEADERS.indexOf("status") + 1).setValue("done");
  return { ok: true };
}

// ---- Anonymous feedback after appointments ("Feedback" tab) ----
// The link only carries the service type (e.g. #feedback=si), never who the client is. Only the day it came in
// is kept (no time), so a review can't be matched to an appointment by the clock.
// okToShare = the client ticked "okay to post"; showOnSite = you chose to show it on the homepage (Feedback tab in admin).
const FEEDBACK_HEADERS = ["id", "receivedOn", "service", "rating", "bookAgain", "enjoyed", "improve", "okToShare", "showOnSite", "hidden", "addedBy"];
const FEEDBACK_AGAIN = ["Yes", "Maybe", "No"];
function feedbackUrl_(b){ const k = b ? guideKey_(b) : ""; return SITE_URL + "#feedback" + (k && k !== "general" ? "=" + k : ""); }
function feedbackSheet_(){
  const sh = getOrCreateSheet("Feedback");
  if(sh.getLastRow() === 0){
    sh.getRange(1, 1, 1, FEEDBACK_HEADERS.length).setValues([FEEDBACK_HEADERS]);
    styleHeaderRow(sh.getRange(1, 1, 1, FEEDBACK_HEADERS.length)); sh.setFrozenRows(1); sh.setTabColor(COLORS.pink);
    [90, 100, 130, 60, 80, 380, 380, 90, 90].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  }
  if(sh.getMaxColumns() < FEEDBACK_HEADERS.length) sh.insertColumnsAfter(sh.getMaxColumns(), FEEDBACK_HEADERS.length - sh.getMaxColumns());   // older tabs are too narrow for the new columns
  if(String(sh.getRange(1, FEEDBACK_HEADERS.length).getValue()) === ""){     // tabs made before reviews existed get the new columns
    sh.getRange(1, 1, 1, FEEDBACK_HEADERS.length).setValues([FEEDBACK_HEADERS]);
    styleHeaderRow(sh.getRange(1, 1, 1, FEEDBACK_HEADERS.length));
  }
  return sh;
}
function readFeedback_(){
  const sh0 = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Feedback");
  if(!sh0 || sh0.getLastRow() < 2) return [];
  const sh = feedbackSheet_();                                   // makes sure the newer columns (hidden, addedBy) exist before reading them
  return sh.getRange(2, 1, sh.getLastRow() - 1, FEEDBACK_HEADERS.length).getValues().map((r, i) => ({
    id: String(r[0]), on: asDate(r[1]) || String(r[1]), service: String(r[2]), rating: Number(r[3]) || 0,
    again: String(r[4]), enjoyed: String(r[5]), improve: String(r[6]), share: isTrue(r[7]), shown: isTrue(r[8]),
    hidden: isTrue(r[9]), added: String(r[10] || ""), row: i + 2
  })).filter(f => f.id);
}
function handleFeedback(body){
  if(body.website) return { ok: true };                          // hidden field only bots fill in
  const rating = Math.round(Number(body.rating));
  const again = FEEDBACK_AGAIN.indexOf(body.again) !== -1 ? body.again : "";
  const enjoyed = clip(body.enjoyed, 1500), improve = clip(body.improve, 1500), share = body.share === true;
  const g = AFTERCARE_GUIDES[String(body.service || "")], service = g ? (g === AFTERCARE_GUIDES.general ? "Other" : g.title) : "";
  if(!(rating >= 1 && rating <= 5)) return { ok: false, error: "Tap a star rating first." };
  const cache = CacheService.getScriptCache();                   // flood protection: 30 an hour overall
  const hourly = Number(cache.get("fb_hour") || 0);
  if(hourly >= 30) return { ok: false, error: "Lots of feedback right now. Please try again in a little while." };
  cache.put("fb_hour", String(hourly + 1), 3600);
  const day = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "MM/dd/yyyy");
  feedbackSheet_().appendRow([Utilities.getUuid().slice(0, 8), day, service, rating, again, enjoyed, improve, share, false, false, ""]);
  try{
    sendMail_({ to: OWNER_EMAIL, subject: "⭐ New anonymous feedback: " + rating + "/5" + (service ? " (" + service + ")" : ""),
      body: "Someone left feedback on your website.\n\nRating: " + "★".repeat(rating) + "☆".repeat(5 - rating) + " (" + rating + "/5)\n" +
            (service ? "Service: " + service + "\n" : "") + (again ? "Would book again: " + again + "\n" : "") +
            "\nWhat they enjoyed:\n" + (enjoyed || "(left blank)") + "\n\nWhat could be better:\n" + (improve || "(left blank)") +
            (share && enjoyed ? "\n\nThey said it's okay to post what they enjoyed as a review. To show it on your homepage, tap \"Show on website\" in the Feedback tab of your admin site." : "") +
            "\n\nAll feedback is in the Feedback tab of your Sheet and in the Feedback tab of your admin site." });
  }catch(e){}
  return { ok: true };
}

// Turn one review on or off for the homepage. Only works for people who said it's okay to post.
// Hide a response (a duplicate, a test): it leaves your list, your average and your homepage. Unhide brings it back.
function handleFeedbackHide(body){
  const f = readFeedback_().find(x => x.id === String(body.id || ""));
  if(!f) return { ok: false, error: "Feedback not found" };
  feedbackSheet_().getRange(f.row, FEEDBACK_HEADERS.indexOf("hidden") + 1).setValue(!!body.hidden);
  try{ CacheService.getScriptCache().remove("pubcfg"); }catch(e){}
  return { ok: true };
}
// A review a client sent you somewhere else (text, DM) and said you can post. It goes straight on your homepage.
function handleFeedbackAdd(body){
  const rating = Math.round(Number(body.rating)), words = clip(body.words, 1500).trim(), name = clip(body.name, 40).trim(), service = clip(body.service, 60).trim();
  if(!(rating >= 1 && rating <= 5)) return { ok: false, error: "Pick the stars first." };
  if(!words) return { ok: false, error: "Type what they said." };
  const day = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "MM/dd/yyyy"), id = Utilities.getUuid().slice(0, 8);
  feedbackSheet_().appendRow([id, day, service, rating, "", words, "", true, true, false, "you" + (name ? ": " + name : "")]);
  try{ CacheService.getScriptCache().remove("pubcfg"); }catch(e){}
  return { ok: true, feedback: readFeedback_().reverse().slice(0, 200) };
}
function handleFeedbackShow(body){
  const f = readFeedback_().find(x => x.id === String(body.id || ""));
  if(!f) return { ok: false, error: "Feedback not found" };
  if(!f.share && body.shown) return { ok: false, error: "They didn't say it's okay to post this one." };
  feedbackSheet_().getRange(f.row, FEEDBACK_HEADERS.indexOf("showOnSite") + 1).setValue(!!body.shown);
  try{ CacheService.getScriptCache().remove("pubcfg"); }catch(e){}          // homepage picks it up right away
  return { ok: true };
}
// The reviews the homepage pops up: only ones the client okayed AND you switched on. Just the stars, the
// "what I enjoyed" words, and the service, never the "could be better" part.
function publicReviews_(){
  try{
    return readFeedback_().filter(f => f.share && f.shown && !f.hidden && f.enjoyed.trim()).reverse().slice(0, 30)
      .map(f => ({ r: f.rating, t: f.enjoyed.trim(), s: [f.added.replace(/^you:?\s*/, ""), f.service].filter(Boolean).join(" · ") }));
  }catch(e){ return []; }
}

// Your overall rating for the homepage: the average of EVERY feedback star rating (not only the ones you show), and how many.
function reviewStats_(){
  try{
    const r = readFeedback_().filter(f => !f.hidden).map(f => f.rating).filter(n => n >= 1 && n <= 5);
    return r.length ? { avg: Math.round(r.reduce((a, b) => a + b, 0) / r.length * 10) / 10, n: r.length } : { avg: 0, n: 0 };
  }catch(e){ return { avg: 0, n: 0 }; }
}

function handleCustomEmail(body){
  const b = readBookings().find(x => x.id === body.key);
  if(!b) return { ok: false, error: "Booking not found" };
  ensureToken(b);
  const ok = sendTemplate(b, "custom", null, { subject: clip(body.subject, 200), body: clip(body.body, 6000), button: clip(body.button, 60) });
  return { ok: ok, error: ok ? "" : "Email didn't send — check the address, subject, and message." };
}

// Add an appointment yourself — a DM booking, a walk-in, or an old client from before the site.
function handleAdminCreate(body){
  return withLock(() => {
    const sheet = getSheet(), cols = getColumns(sheet), all = readBookings();
    const f = normalizeChanges(body.fields || {});
    if(!String(f.name || "").trim()) return { ok: false, error: "Add her name." };
    const status = VALID_STATUSES.indexOf(f.status) !== -1 ? f.status : "approved";
    const id = "b_" + Date.now() + "_" + Math.floor(Math.random() * 10000);
    const values = {
      id: id, name: f.name, phone: f.phone || "", ig: f.ig || "", email: f.email || "", date: f.date || "", time: f.time || "",
      notes: f.notes || "", serviceLabel: f.serviceLabel || "Appointment", total: f.total === undefined ? "" : f.total, status: status,
      submittedAt: formatTimestamp(Date.now()), bookingType: "solo", kitComp: false, kitPacked: false,
      depositPaid: !!f.depositPaid, depositRefunded: false, checks: "", approvalEmailed: !body.sendEmail, shipped: false,
      serviced: !!f.serviced, servicedOn: f.serviced ? (f.date || formatDateStr("")) : "", amountPaid: f.amountPaid === undefined ? "" : f.amountPaid,
      tip: f.tip === undefined ? "" : f.tip, hairCost: f.hairCost === undefined ? "" : f.hairCost, hairOrdered: !!f.hairOrdered,
      manageToken: newToken_(), source: "added by you", depositEmailed: !!f.depositPaid
    };
    if(status === "approved") values.visitCount = approvedCount(all, values.phone, -1) + 1;
    const row = new Array(cols.width).fill("");
    Object.keys(values).forEach(k => { if(cols.map[k] !== undefined) row[cols.map[k]] = values[k]; });
    const targetRow = (all.length ? Math.max.apply(null, all.map(b => b.row)) : 1) + 1;
    sheet.getRange(targetRow, 1, 1, cols.width).setValues([row]);
    const b = readBookings().find(x => x.id === id);
    if(b && body.sendEmail && b.email && status === "approved") emailApproved(b);
    refreshSoon();
    return { ok: true, booking: adminBooking(readBookings().find(x => x.id === id), getSettings()) };
  });
}

/* ---------- daily prep reminder (hair to order, kits to pack, appointments to wrap up) ---------- */
const PREP_DAYS = 5;          // remind this many days ahead

// Already finished, by any sign you left: ticked done, a done date, what they paid, or the thank-you email sent/skipped.
function wrappedUp_(b){
  return isServiced(b) || String(b.servicedOn || "").trim() !== "" || hasReceived(b) || String(b.rebookEmailed || "").trim() !== "";
}
function prepItems(all){
  const today = new Date(); today.setHours(0, 0, 0, 0);
  const limit = new Date(today.getTime() + PREP_DAYS * 864e5);
  const prep = [], wrap = [];
  // the same client's appointment on the same day counts as wrapped up if you finished any copy of it (duplicates / reschedules)
  const doneDays = {};
  all.forEach(b => { const d = parseDay(b); if(d && wrappedUp_(b)) doneDays[phoneKey(b.phone || "") + "|" + d.getTime()] = true; });
  all.forEach(b => {
    const d = parseDay(b);
    if(!d) return;
    if((b.status === "approved") && d >= today && d <= limit){
      const hair = needsHairFromMe(b) && !isHairOrdered(b), kit = kitTier(b) !== "—" && !isPacked(b);
      if(hair || kit) prep.push({ b: b, hair: hair, kit: kit, days: Math.round((d - today) / 864e5) });
    }
    if(b.status === "approved" && d < today && !wrappedUp_(b) && !doneDays[phoneKey(b.phone || "") + "|" + d.getTime()] && (today - d) < 30 * 864e5) wrap.push(b);
  });
  prep.sort((a, c) => a.days - c.days);
  return { prep: prep, wrap: wrap };
}

function dailyPrepReminder(){
  try{ sendPendingRebooks_(); }catch(e){ console.error("rebook sweep failed: " + e); }
  try{ sendReviewAsks_(); }catch(e){ console.error("review ask sweep failed: " + e); }
  const { prep, wrap } = prepItems(readBookings());
  if(!prep.length && !wrap.length) return;
  const lines = [];
  if(prep.length){
    lines.push("TO PREP (next " + PREP_DAYS + " days):");
    prep.forEach(p => lines.push("• " + p.b.name + " — " + whenText(p.b) + " (" + (p.days === 0 ? "today" : p.days === 1 ? "tomorrow" : "in " + p.days + " days") + ")" +
      (p.hair ? "\n   ✂ Order hair: " + hairDetails(p.b) : "") + (p.kit ? "\n   🎁 Pack " + kitTier(p.b) + " care kit" : "")));
    lines.push("");
  }
  if(wrap.length){
    lines.push("TO WRAP UP (mark done + what they paid & tipped):");
    wrap.forEach(b => lines.push("• " + b.name + " — " + whenText(b)));
    lines.push("");
  }
  lines.push("Check them off in your admin site: " + SITE_URL + "admin.html");
  notifyMe("💗 Ehiffect prep: " + (prep.length ? prep.length + " to prep" : "") + (prep.length && wrap.length ? " · " : "") + (wrap.length ? wrap.length + " to wrap up" : ""), lines.join("\n"));
}

// Copies the whole spreadsheet (every tab + the script) into a Drive folder, keeping the newest 8 copies.
const BACKUP_FOLDER = "Ehiffect Backups";
const BACKUP_KEEP = 8;
function backupNow(silent){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const folders = DriveApp.getFoldersByName(BACKUP_FOLDER);
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(BACKUP_FOLDER);
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH.mm");
  DriveApp.getFileById(ss.getId()).makeCopy("Ehiffect backup " + stamp, folder);
  // keep only the newest BACKUP_KEEP copies (older ones go to your Drive trash, not deleted forever)
  const files = [];
  const it = folder.getFiles();
  while(it.hasNext()){ const f = it.next(); files.push({ f: f, t: f.getDateCreated().getTime() }); }
  files.sort((a, b) => b.t - a.t).slice(BACKUP_KEEP).forEach(x => { try{ x.f.setTrashed(true); }catch(e){} });
  try{ PropertiesService.getScriptProperties().setProperty("lastBackup", Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "MMM d, h:mm a")); }catch(e){}
  if(!silent) ss.toast("Backup saved to the \"" + BACKUP_FOLDER + "\" folder in your Google Drive.", "Ehiffect", 8);
}

function weeklyBackup(){ try{ backupNow(true); }catch(err){ console.error("weekly backup failed: " + err); } }

// Makes sure a backup runs every Sunday around 3 AM (never makes a duplicate).
function ensureBackupTrigger(){
  const exists = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === "weeklyBackup");
  if(!exists) ScriptApp.newTrigger("weeklyBackup").timeBased().onWeekDay(ScriptApp.WeekDay.SUNDAY).atHour(3).create();
  return !exists;
}
function turnOnWeeklyBackup(){
  const created = ensureBackupTrigger();
  SpreadsheetApp.getActiveSpreadsheet().toast(created ? "Done — your sheet is copied to Drive every Sunday night (newest 8 kept)." : "Already on.", "Ehiffect", 8);
}

// Makes sure the morning reminder runs every day around 9 AM (never makes a duplicate).
function ensurePrepTrigger(){
  const exists = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === "dailyPrepReminder");
  if(!exists) ScriptApp.newTrigger("dailyPrepReminder").timeBased().everyDays(1).atHour(9).create();
  return !exists;
}
// Checks (at most once every few hours) that the morning prep email and the keep-warm ping are scheduled.
// Listing triggers is slow, so it must not happen on every admin page load.
function ensureTriggersOnce_(){
  const cache = CacheService.getScriptCache();
  if(cache.get("triggersOk")) return;
  try{ ensurePrepTrigger(); }catch(e){}
  try{ ensureReportTrigger(); }catch(e){}
  try{ if(studioAddress_()) ensureDayOfTrigger_(); }catch(e){}
  try{ ensureConfirmTrigger_(); }catch(e){}
  try{ ensureCalendarTrigger_(); }catch(e){}
  try{
    if(!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === "keepWarm"))
      ScriptApp.newTrigger("keepWarm").timeBased().everyMinutes(5).create();
  }catch(e){}
  try{ cache.put("triggersOk", "1", 6 * 3600); }catch(e){}
}
// Does nothing — it just wakes the script up every few minutes so the admin page doesn't hit a slow "cold start".
function keepWarm(){ return 1; }

function turnOnPrepReminders(){
  const created = ensurePrepTrigger();
  SpreadsheetApp.getActiveSpreadsheet().toast(created ? "Done — you'll get a prep email every morning around 9 AM (only when there's something to do)." : "Already on.", "Ehiffect", 8);
}

function adminApi(action, body){
  if(action === "adminData"){ ensureTriggersOnce_(); return adminData(); }
  if(action === "adminCreate") return handleAdminCreate(body);
  if(action === "adminDelete") return handleAdminDelete(body);
  if(action === "saveConfig") return handleSaveConfig(body);
  if(action === "inquiryDone") return handleInquiryDone(body);
  if(action === "calendarSync") return adminCalendar_(body);
  if(action === "regularsSave") return handleRegularsSave(body);
  if(action === "feedbackShow") return handleFeedbackShow(body);
  if(action === "feedbackHide") return handleFeedbackHide(body);
  if(action === "feedbackAdd") return handleFeedbackAdd(body);
  if(action === "emailDraft") return emailDraft(body);
  if(action === "adminAct") return handleAdminAct(body);
  if(action === "customEmail") return handleCustomEmail(body);
  if(action === "saveTemplate"){ saveTemplate(body.kind, body.reset ? null : body.template); return { ok: true, templates: getTemplates() }; }
  if(action === "setDaysOff"){ const d = setDaysOff(body.daysOff); return { ok: true, daysOff: d }; }
  if(action === "reply"){ return handleReply(body); }
  if(["chatList", "chatGet", "chatSend", "chatDelete", "inviteList", "inviteSend"].indexOf(action) !== -1) return adminChat_(action, body);
  return { ok: false, error: "unknown action" };
}


/* ================================================================
   6. AUTOMATIC UPDATES & MENU
   ================================================================ */

/* ---------- WEEKLY REPORT (Mondays ~8 AM, emailed to REPORT_EMAIL) ---------- */
function servicedDate_(b){
  const t = new Date(String(asDate(b.servicedOn) || b.servicedOn || ""));
  if(!isNaN(t.getTime())) return t;
  return parseDay(b);
}
function weeklyReportData_(all, now){
  const today = new Date(now); today.setHours(0, 0, 0, 0);
  const start = new Date(today.getTime() - 7 * 864e5), end = today;             // last 7 days: [start, today)
  const next = new Date(today.getTime() + 7 * 864e5);
  const num = v => (v === "" || v === undefined || isNaN(Number(v))) ? 0 : Number(v);
  const done = all.filter(b => isServiced(b) && (d => d && d >= start && d < end)(servicedDate_(b)));
  const made = all.filter(b => { const t = bookedAt(b); return t >= start.getTime() && t < end.getTime(); });
  const upcoming = all.filter(b => b.status === "approved" && !isServiced(b) && (d => d && d >= today && d < next)(parseDay(b)))
    .sort((a, c) => parseDay(a) - parseDay(c));
  const pending = all.filter(b => b.status === "pending");
  const wrap = all.filter(b => b.status === "approved" && !isServiced(b) && (d => d && d < today && (today - d) < 30 * 864e5)(parseDay(b)));
  const refunds = all.filter(b => (b.status === "denied" || b.status === "cancelled") && isPaid(b) && !isRefunded(b));
  let questions = 0; try{ questions = readInquiries_().filter(q => q.status === "new").length; }catch(e){}
  let feedback = []; try{ feedback = readFeedback_().filter(f => (d => !isNaN(d) && d >= start && d < end)(new Date(f.on))); }catch(e){}
  const paid = done.reduce((t, b) => t + num(b.amountPaid), 0), tips = done.reduce((t, b) => t + num(b.tip), 0), hair = done.reduce((t, b) => t + num(b.hairCost), 0);
  return { start: start, end: new Date(end.getTime() - 864e5), done: done, made: made, upcoming: upcoming, pending: pending, wrap: wrap, refunds: refunds,
           questions: questions, feedback: feedback, paid: paid, tips: tips, hair: hair,
           cancelled: made.filter(b => b.status === "cancelled" || b.status === "denied").length };
}
function weeklyReportText_(r){
  const fmt = d => Utilities.formatDate(d, Session.getScriptTimeZone(), "MMM d");
  const $ = n => "$" + (Math.round(n * 100) / 100);
  const L = ["YOUR WEEK: " + fmt(r.start) + " to " + fmt(r.end), ""];
  L.push("LAST WEEK",
    "• Appointments finished: " + r.done.length,
    "• Money collected: " + $(r.paid) + (r.tips ? " + " + $(r.tips) + " in tips" : ""),
    "• Hair & supplies you bought: " + $(r.hair),
    "• Left over after hair: " + $(r.paid + r.tips - r.hair),
    "• New booking requests: " + r.made.length + (r.cancelled ? " (" + r.cancelled + " cancelled or denied)" : ""));
  if(r.feedback.length) L.push("• Anonymous feedback: " + r.feedback.length + ", averaging " +
    (Math.round(r.feedback.reduce((t, f) => t + f.rating, 0) / r.feedback.length * 10) / 10) + "/5 (read it in the Feedback tab of your admin site)");
  L.push("");
  L.push("COMING UP (next 7 days): " + (r.upcoming.length ? r.upcoming.length : "nothing booked yet"));
  r.upcoming.forEach(b => L.push("• " + b.name + ", " + whenText(b) + " (" + plainService_(b) + ")" + (isPaid(b) ? "" : " [no deposit yet]")));
  L.push("");
  const todo = [];
  if(r.pending.length) todo.push(r.pending.length + " request" + (r.pending.length > 1 ? "s" : "") + " waiting for you to approve or deny: " + r.pending.slice(0, 8).map(b => b.name).join(", "));
  if(r.wrap.length) todo.push(r.wrap.length + " appointment" + (r.wrap.length > 1 ? "s" : "") + " to wrap up (mark done, what they paid and tipped): " + r.wrap.slice(0, 8).map(b => b.name).join(", "));
  if(r.refunds.length) todo.push(r.refunds.length + " deposit" + (r.refunds.length > 1 ? "s" : "") + " to send back: " + r.refunds.slice(0, 8).map(b => b.name).join(", "));
  if(r.questions) todo.push(r.questions + " question" + (r.questions > 1 ? "s" : "") + " from the website to answer");
  L.push("NEEDS YOU: " + (todo.length ? "" : "nothing, you're all caught up!"));
  todo.forEach(t => L.push("• " + t));
  L.push("", "Open your admin site: " + SITE_URL + "admin.html");
  return L.join("\n");
}
function weeklyReport(){
  try{
    const r = weeklyReportData_(readBookings(), new Date());
    sendMail_({ to: REPORT_EMAIL, subject: "💗 Ehiffect weekly report: " + r.done.length + " done, " + r.made.length + " new requests", body: weeklyReportText_(r) });
  }catch(err){ console.error("weekly report failed: " + err); }
}
function ensureReportTrigger(){
  const exists = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === "weeklyReport");
  if(!exists) ScriptApp.newTrigger("weeklyReport").timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(8).create();
  return !exists;
}
function turnOnWeeklyReport(){
  const created = ensureReportTrigger();
  SpreadsheetApp.getActiveSpreadsheet().toast(created ? "Done. Every Monday morning a report goes to " + REPORT_EMAIL + "." : "Already on.", "Ehiffect", 8);
}
function sendWeeklyReportNow(){
  weeklyReport();
  SpreadsheetApp.getActiveSpreadsheet().toast("Sent a report to " + REPORT_EMAIL + ".", "Ehiffect", 8);
}

function onOpen(){
  SpreadsheetApp.getUi().createMenu("Ehiffect")
    .addItem("Set dashboard passcode", "setAdminPasscode")
    .addItem("Set regulars password", "setRegularsPassword")
    .addItem("Set studio address", "setStudioAddress")
    .addItem("Set up Square payments", "setupSquarePayments")
    .addItem("Turn off Square payments", "turnOffSquarePayments")
    .addItem("Create Ehiffect appointments calendar", "createEhiffectCalendar")
    .addItem("Refresh dashboard & clients", "refreshViews")
    .addItem("Open Hair Orders", "openHairOrders")
    .addItem("Open Client Updates", "openClientUpdates")
    .addItem("Turn on daily prep reminders", "turnOnPrepReminders")
    .addItem("Set up / restyle all sheets", "formatSheet")
    .addItem("Tidy Bookings (newest first, denied tucked away)", "sortBookingsNewestFirst")
    .addItem("Peek at hidden denied / rescheduled rows in Bookings", "peekHiddenRows")
    .addItem("Sync approved bookings to Google Calendar", "syncCalendarNow")
    .addItem("Turn on approval emails", "setupApprovalEmails")
    .addItem("Which email am I sending from?", "checkEmailSender")
    .addItem("Back up the sheet now", "backupNow")
    .addItem("Turn on weekly backup", "turnOnWeeklyBackup")
    .addItem("Turn on weekly report email", "turnOnWeeklyReport")
    .addItem("Send the weekly report now", "sendWeeklyReportNow")
    .addToUi();
}

// ---- Dashboard layout. Every fixed row lives here; writeDashboardSheet draws around these and
// handleSheetEdit / onSelectionChange listen to the cells derived from them. Change a row in ONE place only.
const ROW = {
  VIEW: 8,                 // "Details" list: selector + title
  HEAD: 9, TOP: 10, N: 12, // its column headings, first data row, and how many rows it shows
  OPEN: 24,                // "Open a booking" (title row; the picker, banner and card follow)
  MAIL: 35,                // "Send an email"
  KITS: 41,                // "Kits"
  REV: 46,                 // Revenue & charts tick (the chart panel is the 11 rows below it)
  SET: 59                  // Settings
};
const CHART_ROWS = 11;
const VIEW_COL = 76, HEAD_COL = 88, HIDE_TO = 100;     // hidden helper tables (far right): list rows, list headings

const VIEW_KEYS = ["Approved", "Pending", "Overdue replies", "Awaiting deposit", "Kits to pack", "Alerts", "Latest bookings",
                   "Refunds owed", "Denied / rescheduled", "Bundle orders", "Deals used"];

// The six boxes along the top: which columns each covers, and which list it opens when clicked.
const TILE_DEFS = [
  { span: [1, 2], key: "Approved" }, { span: [3, 4], key: "Pending" }, { span: [5, 5], key: "Overdue replies" },
  { span: [6, 6], key: "Awaiting deposit" }, { span: [7, 8], key: "Kits to pack" }, { span: [9, 9], key: "Alerts" }
];

const DASH = {
  VIEW: "B" + ROW.VIEW,
  PICK: "B" + (ROW.OPEN + 1),
  DEP: "H" + (ROW.OPEN + 4), GRAND: "H" + (ROW.OPEN + 5), RECV: "H" + (ROW.OPEN + 6),
  SERV: "H" + (ROW.OPEN + 7), PACK: "H" + (ROW.OPEN + 8), SHIP: "H" + (ROW.OPEN + 9),   // the card's ticks / inputs
  GRAND_NOTE: "I" + (ROW.OPEN + 5),
  MAIL_TYPE: "B" + (ROW.MAIL + 1), MAIL_SUBJECT: "E" + (ROW.MAIL + 1), MAIL_BODY: "B" + (ROW.MAIL + 2),
  SEND: "H" + (ROW.MAIL + 3), SEND_NOTE: "I" + (ROW.MAIL + 3),
  KPICK: "B" + (ROW.KITS + 1), KPACK: "H" + (ROW.KITS + 2), KSHIP: "H" + (ROW.KITS + 3),  // Kits section
  REV: "B" + ROW.REV
};
const DASH_SETTING_CELLS = {};
DASH_SETTING_CELLS["C" + ROW.SET] = "depositAmount";
DASH_SETTING_CELLS["E" + ROW.SET] = "responseHours";
DASH_SETTING_CELLS["G" + ROW.SET] = "minGapMinutes";

// "#6 · Manuela Ahon · 10/17/2026 · approved" — how a booking is named in the dropdowns (the # is its Bookings row).
function bookingLabel(b){ return "#" + b.row + " · " + (b.name || "?") + " · " + (asDate(b.date) || "no date") + " · " + b.status; }

// Clicking a box along the top switches the Details list; clicking a name in the list opens that booking
// in "Open a booking". (Sheets has no real click event — this runs whenever the selected cell changes,
// and it's a "simple trigger", so it needs no setup.)
function onSelectionChange(e){
  try{
    const sheet = e.range.getSheet();
    if(sheet.getName() !== "Dashboard") return;
    const row = e.range.getRow(), col = e.range.getColumn();
    if(e.range.getNumRows() > 3 || e.range.getNumColumns() > 9) return;
    if(row >= 4 && row <= 6){
      const tile = TILE_DEFS.filter(d => col >= d.span[0] && col <= d.span[1])[0];
      const cell = sheet.getRange(DASH.VIEW);
      if(tile && cell.getValue() !== tile.key) cell.setValue(tile.key);
      return;
    }
    if(row >= ROW.TOP && row < ROW.TOP + ROW.N) openFromList(sheet, row - ROW.TOP);
  }catch(err){ /* never get in the way of clicking around */ }
}

function openFromList(dash, idx){
  const key = String(dash.getRange(DASH.VIEW).getValue());
  const n = Number(dash.getRange(1, VIEW_COL + 11).getValue()) || 0;
  if(!n) return;
  const mine = dash.getRange(2, VIEW_COL, n, 11).getValues().filter(r => r[0] === key);
  const hit = mine[idx];
  if(!hit || !hit[10]) return;
  const label = String(hit[10]), pick = dash.getRange(DASH.PICK);
  if(String(pick.getValue()) !== label){
    pick.setValue(label);
    const row = Number((label.match(/^#(\d+)/) || [])[1]);
    try{ if(row) loadCard(dash, row, getSettings().depositAmount); }
    catch(err){ [DASH.DEP, DASH.SERV, DASH.PACK, DASH.SHIP].forEach(a => dash.getRange(a).setValue(false)); }
  }
  dash.setActiveRange(pick);                                    // jumps the screen down to the booking
}

const EMAIL_TYPES = [
  "Approval — you're booked", "Deposit reminder", "Appointment reminder", "Can't take this booking",
  "Reschedule — pick a new date", "Kit shipped", "Thank you"
];

// Which template makes sense for this booking right now.
function defaultEmailType(b){
  if(!b) return EMAIL_TYPES[0];
  if(b.status === "denied" || b.status === "cancelled") return EMAIL_TYPES[3];
  if(b.status === "rescheduled") return EMAIL_TYPES[4];
  if(isServiced(b)) return EMAIL_TYPES[6];
  if(b.status === "pending") return EMAIL_TYPES[0];
  if(b.status === "approved" && !isPaid(b)) return EMAIL_TYPES[1];
  return EMAIL_TYPES[2];
}

// The little ready-made email for a booking. You can edit the text in the sheet before sending.
function emailTemplate(type, b, dep){
  if(!b) return { subject: "", body: "" };
  dep = depositFor_(b);
  const hi = "Hi " + firstName(b) + ",\n\n";
  const footer = "\n\nQuestions? Just reply to this email or DM @ehiffect on Instagram.\n\nEhi";
  const owed = isPaid(b) && !isRefunded(b);
  switch(EMAIL_TYPES.indexOf(type)){
    case 1:
      return { subject: "Quick reminder: your Ehiffect deposit",
        body: hi + "Just a reminder to send your $" + dep + " deposit to " + CASHTAG + " on Cash App to keep your spot on " + whenText(b) +
              ". It comes off your total at your appointment." + footer };
    case 2:
      return { subject: "Reminder: your Ehiffect appointment",
        body: hi + "A reminder that your " + plainService_(b) + " is " + whenText(b) + ". Please come with your hair already washed and dried " +
              "(I don't currently offer washing/drying services), and let me know ASAP if anything changes. See you soon!" + footer };
    case 3:
      return { subject: "About your Ehiffect booking",
        body: hi + "Thank you so much for requesting " + plainService_(b) + " on " + whenText(b) + ". Unfortunately I'm not able to take that booking." +
              (owed ? " Your $" + dep + " deposit will be sent back to you." : "") + footer };
    case 4:
      return { subject: "Let's find a new date for your Ehiffect appointment",
        body: hi + "I need to move your " + plainService_(b) + " that was set for " + whenText(b) + ". Could you reply with a couple of dates and times " +
              "that work for you, or pick a new day on the booking site?" +
              (owed ? " Your $" + dep + " deposit carries over to the new date, so you won't pay it twice." : "") + footer };
    case 5:
      return { subject: "Your Ehiffect order has shipped",
        body: hi + "Good news, your order has shipped! Thank you so much for supporting Ehiffect. Let me know when it arrives, and reach out if you have any questions." + footer };
    case 6:
      return { subject: "Thank you from Ehiffect",
        body: hi + "Thank you so much for coming in. I hope you love your " + plainService_(b) + "! If you post it, tag @ehiffect so I can see it." +
              "\n\nI'd love to hear how it went. This quick feedback form is anonymous: " + feedbackUrl_(b) + footer };
    default:
      return { subject: "Your Ehiffect appointment is approved!", body: approvalEmailBody(b, dep) };
  }
}

// Changing a Status dropdown in the Bookings tab keeps everything else in sync, and emails the
// client when it becomes "approved". The Dashboard's ticks and boxes are handled below too.
//
// This is deliberately NOT named onEdit: Google runs a plain onEdit() with restricted permissions,
// and one thing it blocks is sending email — so approving from the dropdown silently never emailed
// anyone (approving from the website worked because that runs differently). Running it as an
// installable trigger (set up by ensureEditTrigger below) gives it permission to send.
function handleSheetEdit(e){
  try{
    const sheet = e.range.getSheet();
    if(sheet.getName() === "Dashboard"){
      handleDashboardEdit(sheet, e.range.getA1Notation().split(":")[0]);   // merged cells report a range; use its first cell
      return;
    }
    if(sheet.getName() === "Denied & Rescheduled"){ handleMovedEdit(sheet, e.range.getRow(), e.range.getColumn()); return; }
    if(sheet.getName() === "Hair Orders"){ handleHairEdit(sheet, e.range.getRow(), e.range.getColumn()); return; }
    if(sheet.getName() === "Client Updates"){ handleUpdatesEdit(sheet, e.range.getRow(), e.range.getColumn()); return; }
    if(sheet.getName() !== "Bookings" || e.range.getRow() < 2) return;
    const cols = getColumns(sheet).map;
    const col = e.range.getColumn();
    const watched = [cols.status, cols.depositPaid, cols.depositRefunded, cols.kitComp, cols.kitPacked, cols.shipped, cols.serviced,
                     cols.amountPaid, cols.grandTotal, cols.date, cols.time].map(i => i + 1);
    if(watched.indexOf(col) === -1) return;
    if(col === cols.serviced + 1){
      const on = e.range.getValue() === true;
      stampServiced(sheet, cols, e.range.getRow(), on);
      if(on){ const me = readBookings().filter(x => x.row === e.range.getRow())[0]; if(me) maybeSendRebook_(me); }
    }
    if(col === cols.status + 1 && String(e.value).trim() === "approved"){
      const approvedBooking = applyApproval(sheet, cols, e.range.getRow());
      if(approvedBooking) sendApprovalEmail(approvedBooking);
    }
    // client emails for the other changes you make by hand in Bookings
    if(e.range.getNumRows() === 1){
      const me = readBookings().find(x => x.row === e.range.getRow());
      if(me){
        const st = String(e.value || "").trim();
        if(col === cols.status + 1 && (st === "denied" || st === "cancelled")) emailStatusChange(me, st);
        if(col === cols.depositPaid + 1 && isPaid(me) && !isTrue(me.depositEmailed) && me.status === "approved"){
          if(emailDepositReceived(me)) setCell(sheet, cols, "depositEmailed", me.row, true);
        }
        if((col === cols.date + 1 || col === cols.time + 1) && me.status === "approved" && e.oldValue !== undefined && String(e.oldValue) !== String(e.value))
          emailTimeChanged(me);
      }
    }
    refreshViews();
    if(HIDE_MOVED_IN_BOOKINGS && col === cols.status + 1 && ["denied", "rescheduled", "cancelled"].indexOf(String(e.value).trim()) !== -1)
      SpreadsheetApp.getActiveSpreadsheet().toast("Moved to the Denied & Rescheduled tab.", "Ehiffect", 5);
  }catch(err){ console.error("handleSheetEdit failed: " + err); }
}

// Ticks on the Denied & Rescheduled tab: "Refund sent?" (col J) and "Bring back?" (col K).
function handleMovedEdit(sheet, row, col){
  if(row < 4 || (col !== 10 && col !== 11)) return;
  const id = String(sheet.getRange(row, 12).getValue());
  if(!id) return;
  const b = readBookings().filter(x => x.id === id)[0];
  if(!b) return;
  const bookings = getSheet(), cm = getColumns(bookings).map;
  const on = sheet.getRange(row, col).getValue() === true;
  if(col === 10) setCell(bookings, cm, "depositRefunded", b.row, on);
  else if(on) setCell(bookings, cm, "status", b.row, "pending");      // returns to the top of Bookings, waiting for your reply
  refreshViews();
  if(col === 11 && on) SpreadsheetApp.getActiveSpreadsheet().toast("Brought back to Bookings as pending.", "Ehiffect", 5);
}

// Writes the Serviced tick's date (stamped the first time it's ticked, cleared on untick).
function stampServiced(sheet, cols, row, on){
  const dateCell = sheet.getRange(row, cols.servicedOn + 1);
  if(on){ if(!String(dateCell.getValue()).trim()) dateCell.setNumberFormat("@").setValue(Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "MM/dd/yyyy")); }
  else dateCell.setValue("");
}

// Everything you can click or type on the Dashboard. Choosing a booking just loads its current ticks
// into the boxes; ticking / typing writes straight to that booking in Bookings and refreshes the sheet.
function handleDashboardEdit(dash, a1){
  const settingCells = DASH_SETTING_CELLS;
  if(settingCells[a1]){
    const n = Number(dash.getRange(a1).getValue());
    if(!isNaN(n) && n > 0) saveSetting(settingCells[a1], n);
    refreshViews();
    return;
  }
  if(a1 === DASH.REV){ refreshViews(); return; }                // shows / hides the revenue + charts panel
  if(a1 === DASH.VIEW) return;                                  // the Details list is formulas — it updates by itself

  const openRow = label => Number((String(label).match(/^#(\d+)/) || [])[1]);

  // ---- Kits section ----
  if(a1 === DASH.KPICK || a1 === DASH.KPACK || a1 === DASH.KSHIP){
    const row = openRow(dash.getRange(DASH.KPICK).getValue());
    if(!row) return;
    const bookings = getSheet(), colMap = getColumns(bookings).map;
    if(a1 === DASH.KPICK){
      dash.getRange(DASH.KPACK).setValue(isTrue(bookings.getRange(row, colMap.kitPacked + 1).getValue()));
      dash.getRange(DASH.KSHIP).setValue(isTrue(bookings.getRange(row, colMap.shipped + 1).getValue()));
      return;
    }
    setCell(bookings, colMap, a1 === DASH.KPACK ? "kitPacked" : "shipped", row, dash.getRange(a1).getValue() === true);
    refreshViews();
    return;
  }

  // ---- Open a booking card + email ----
  const cardCells = [DASH.PICK, DASH.DEP, DASH.GRAND, DASH.RECV, DASH.SERV, DASH.PACK, DASH.SHIP, DASH.MAIL_TYPE, DASH.SEND];
  if(cardCells.indexOf(a1) === -1) return;
  const row = openRow(dash.getRange(DASH.PICK).getValue());
  if(!row) return;
  const dep = getSettings().depositAmount;

  if(a1 === DASH.PICK){ loadCard(dash, row, dep); return; }

  if(a1 === DASH.MAIL_TYPE){
    const b = readBookings().filter(x => x.row === row)[0];
    const t = emailTemplate(String(dash.getRange(DASH.MAIL_TYPE).getValue()), b, dep);
    dash.getRange(DASH.MAIL_SUBJECT).setValue(t.subject);
    dash.getRange(DASH.MAIL_BODY).setValue(t.body);
    return;
  }
  if(a1 === DASH.SEND){
    if(dash.getRange(DASH.SEND).getValue() === true) sendCardEmail(dash, row);
    return;
  }

  const bookings = getSheet(), colMap = getColumns(bookings).map;
  const cell = dash.getRange(a1), val = cell.getValue();
  if(a1 === DASH.DEP){
    setCell(bookings, colMap, "depositPaid", row, val === true);
    // Ticking "deposit" here emails the client, the same as ticking it in Bookings or your admin site.
    if(val === true){
      const me = readBookings().find(x => x.row === row);
      if(me && me.status === "approved" && !isTrue(me.depositEmailed) && emailDepositReceived(me)) setCell(bookings, colMap, "depositEmailed", row, true);
    }
  }
  else if(a1 === DASH.PACK) setCell(bookings, colMap, "kitPacked", row, val === true);
  else if(a1 === DASH.SHIP) setCell(bookings, colMap, "shipped", row, val === true);
  else if(a1 === DASH.SERV){
    setCell(bookings, colMap, "serviced", row, val === true);
    stampServiced(bookings, colMap, row, val === true);
    if(val === true){ const me = readBookings().filter(x => x.row === row)[0]; if(me) maybeSendRebook_(me); }
  }
  else if(a1 === DASH.RECV){
    if(val !== "" && isNaN(Number(val))) return;
    setCell(bookings, colMap, "amountPaid", row, val === "" ? "" : Number(val));
  }
  else if(a1 === DASH.GRAND){                                    // typing a number overrides it; clearing goes back to automatic
    if(val !== "" && isNaN(Number(val))) return;
    setCell(bookings, colMap, "grandTotal", row, val === "" ? "" : Number(val));
  }
  refreshViews();
}

// Loads one booking's current state into the card's ticks / boxes and drafts its email.
function loadCard(dash, row, dep){
  const b = readBookings().filter(x => x.row === row)[0];
  if(!b) return;
  dash.getRange(DASH.DEP).setValue(isPaid(b));
  dash.getRange(DASH.GRAND).setValue(grandTotalOf(b, dep));
  dash.getRange(DASH.GRAND_NOTE).setValue(grandNote(b));
  dash.getRange(DASH.RECV).setValue(hasReceived(b) ? Number(b.amountPaid) : "");
  dash.getRange(DASH.SERV).setValue(isServiced(b));
  dash.getRange(DASH.PACK).setValue(isPacked(b));
  dash.getRange(DASH.SHIP).setValue(isShipped(b));
  const type = defaultEmailType(b), t = emailTemplate(type, b, dep);
  dash.getRange(DASH.MAIL_TYPE).setValue(type);
  dash.getRange(DASH.MAIL_SUBJECT).setValue(t.subject);
  dash.getRange(DASH.MAIL_BODY).setValue(t.body);
  dash.getRange(DASH.SEND).setValue(false);
  dash.getRange(DASH.SEND_NOTE).setValue("");
}

// Sends the email shown in the card (subject + message exactly as written there) to the client.
function sendCardEmail(dash, row){
  const box = dash.getRange(DASH.SEND), note = dash.getRange(DASH.SEND_NOTE);
  const b = readBookings().filter(x => x.row === row)[0];
  const to = b ? String(b.email || "").trim() : "";
  const subject = String(dash.getRange(DASH.MAIL_SUBJECT).getValue()).trim();
  const body = String(dash.getRange(DASH.MAIL_BODY).getValue());
  box.setValue(false);                                           // un-tick straight away so it can't double-send
  if(!b){ note.setValue("⚠ Couldn't find that booking — pick it again."); return; }
  if(!to){ note.setValue("⚠ No email address on file for " + b.name + " — text them instead."); return; }
  if(!subject || !body.trim()){ note.setValue("⚠ Subject or message is empty."); return; }
  try{
    sendMail_({ to: to, subject: subject, body: body });
    const type = String(dash.getRange(DASH.MAIL_TYPE).getValue());
    const bookings = getSheet(), colMap = getColumns(bookings).map;
    if(type === EMAIL_TYPES[0]) setCell(bookings, colMap, "approvalEmailed", row, true);
    logEmail_({ row: row, email: to }, subject);
    refreshViews();                                              // the "Last email sent" line under the message now shows it
  }catch(err){
    note.setValue("⚠ Couldn't send: " + err.message);
  }
}

// Menu item: puts the newest booking at the top of the Bookings tab (newest = largest id, which is
// a timestamp). New bookings still land at the bottom, so run this again whenever you want it re-sorted.
function sortBookingsNewestFirst(){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  refreshViews();                                               // the tidy-up runs as part of every refresh
  ss.toast("Bookings tidied — newest on top, denied / rescheduled / cancelled at the bottom.", "Ehiffect", 6);
}

// Makes sure the installable edit trigger exists (safe to run any time; never makes a duplicate).
// formatSheet calls this, so re-running it after pasting an update is enough.
function ensureEditTrigger(){
  const exists = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === "handleSheetEdit");
  if(!exists) ScriptApp.newTrigger("handleSheetEdit").forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet()).onEdit().create();
  try{ ensurePrepTrigger(); }catch(e){}
  return !exists;
}

function setupApprovalEmails(){
  const created = ensureEditTrigger();
  SpreadsheetApp.getActiveSpreadsheet().toast(
    created ? "Done — approving from the Status dropdown will now email the client." : "Already on — nothing to change.", "Ehiffect", 8);
}


/* ================================================================
   7. DASHBOARD & CLIENTS TABS (rebuilt automatically)
   ================================================================ */

// Keeps the Bookings tab tidy by itself: live bookings (pending / approved) on top, newest first; denied,
// rescheduled, cancelled and no-show ones sink to the bottom (still there for refunds and history, just out of the way).
// Only rewrites the sheet when the order is actually wrong, so ticking boxes etc. never moves anything.
// Returns true if rows moved.
function tidyBookingsOrder(all){
  if(all.length < 2) return false;
  const rows = all.map(b => b.row).sort((a, c) => a - c);
  if(rows[rows.length - 1] - rows[0] !== rows.length - 1 || rows[0] !== 2) return false;   // gaps / odd layout: leave it alone
  const settled = b => isMoved(b) || b.status === "no-show";
  const desired = all.slice().sort((a, c) => (settled(a) ? 1 : 0) - (settled(c) ? 1 : 0) || byNewest(a, c));
  if(desired.every((b, i) => b.row === rows[i])) return false;                              // already in order
  const sheet = getSheet();
  const width = getColumns(sheet).width;
  const block = sheet.getRange(2, 1, rows.length, width);
  const data = block.getValues();
  block.setValues(desired.map(b => data[b.row - 2]));
  SpreadsheetApp.flush();
  return true;
}

// Hides the denied / rescheduled / cancelled rows in the Bookings tab (they're on the Denied & Rescheduled tab),
// and shows everything else. Rows are hidden, not deleted, so refunds, history and the Dashboard keep working.
function applyBookingsVisibility(all){
  if(!all.length) return;
  const sheet = getSheet();
  const last = Math.max.apply(null, all.map(b => b.row));
  if(last < 2) return;
  sheet.showRows(2, last - 1);
  if(!HIDE_MOVED_IN_BOOKINGS) return;
  const rows = all.filter(isMoved).map(b => b.row).sort((x, y) => x - y);
  let i = 0;
  while(i < rows.length){                                       // hide each run of neighbouring rows in one go
    let j = i;
    while(j + 1 < rows.length && rows[j + 1] === rows[j] + 1) j++;
    sheet.hideRows(rows[i], rows[j] - rows[i] + 1);
    i = j + 1;
  }
}

// Menu item: shows the tucked-away rows in Bookings (they hide again on the next refresh).
function peekHiddenRows(){
  const sheet = getSheet();
  if(sheet.getLastRow() > 1) sheet.showRows(2, sheet.getLastRow() - 1);
  SpreadsheetApp.getActiveSpreadsheet().toast("Showing denied / rescheduled rows — they tuck away again at the next refresh.", "Ehiffect", 6);
}

// Web requests (the website, the admin site, a client's manage-appointment page) shouldn't make a phone wait
// while every tab and the calendar are rebuilt — that's what made saving slow. They call refreshSoon(), which
// answers immediately and schedules ONE rebuild a few seconds later; saves that arrive meanwhile share it.
// The data itself is already written and any email already sent before this; only the sheet's tabs catch up.
function refreshSoon(){
  const props = PropertiesService.getScriptProperties();
  const pending = Number(props.getProperty("refreshPending") || 0);
  if(pending && Date.now() - pending < 3 * 60000) return;        // one is already scheduled
  try{
    ScriptApp.newTrigger("runQueuedRefresh").timeBased().after(5000).create();
    props.setProperty("refreshPending", String(Date.now()));
  }catch(err){
    refreshViews();                                              // couldn't schedule one, so just do it now
  }
}

function runQueuedRefresh(){
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === "runQueuedRefresh")
    .forEach(t => { try{ ScriptApp.deleteTrigger(t); }catch(e){} });
  PropertiesService.getScriptProperties().deleteProperty("refreshPending");   // cleared first, so a save during the rebuild schedules a fresh one
  try{ withLock(() => refreshViews()); }
  catch(err){ console.error("queued refresh couldn't run, trying again: " + err); refreshSoon(); }   // the sheet was busy: try again shortly
}

// Safety net: every 15 minutes the calendar is checked against your approved bookings (only changes are written,
// so it's quick). If a save's own refresh ever gets missed, the calendar still catches up within 15 minutes.
function calendarTick(){
  const lock = LockService.getScriptLock();
  if(!lock.tryLock(5000)) return;                                // busy right now; the next tick gets it
  try{ syncCalendar(); } finally { lock.releaseLock(); }
}
function ensureCalendarTrigger_(){
  if(!CALENDAR_SYNC) return;
  if(!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === "calendarTick"))
    ScriptApp.newTrigger("calendarTick").timeBased().everyMinutes(15).create();
}

function refreshViews(prefetched){
  try{ syncCalendar(); }catch(err){ console.error("calendar sync failed: " + err); }   // first, on its own: nothing else can stop it
  try{
    let all = prefetched || readBookings();
    try{
      if(tidyBookingsOrder(all)){                               // a booking moved (new one, or one was denied / rescheduled)
        all = readBookings();                                   // row numbers changed, so read them again
        const dash = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Dashboard");
        if(dash){ try{ dash.getRange(DASH.PICK).clearContent(); dash.getRange(DASH.KPICK).clearContent(); }catch(e){} }   // the #row in those dropdowns now points elsewhere
      }
    }catch(err){ console.error("tidy failed: " + err); }
    try{ applyBookingsVisibility(all); }catch(err){ console.error("row hiding failed: " + err); }
    syncChecks(all);
    const clients = buildClients(all);
    writeClientsSheet(clients);
    writeKitsSheet(all);
    try{ writeHairSheet(all); }catch(err){ console.error("hair orders tab failed: " + err); }
    try{ if(ensureTokens(all)) all = readBookings(); writeUpdatesSheet(all); }catch(err){ console.error("client updates tab failed: " + err); }
    writeMovedSheet(all);
    writeDashboardSheet(all, clients);
  }catch(err){ console.error("refreshViews failed: " + err); }
}

// Keeps your Google Calendar matching the approved bookings. Cheap on repeat runs: each booking stores a
// fingerprint of what its event looks like, and the calendar is only touched when that changes.
// Returns { added, updated, removed } or { error } so the menu item can tell you what went wrong.
function syncCalendar(){
  let r;
  try{ r = syncCalendarCore(); }catch(err){ r = { error: String(err && err.message || err) }; }
  try{
    PropertiesService.getScriptProperties().setProperty("calendarStatus", JSON.stringify({
      ok: !r.error, text: r.error ? r.error : "synced", at: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "MMM d, h:mm a") }));
  }catch(e){}
  return r;
}

function syncCalendarCore(){
  if(!CALENDAR_SYNC) return { added: 0, updated: 0, removed: 0 };
  let cal;
  try{ cal = calendarId_() ? CalendarApp.getCalendarById(calendarId_()) : CalendarApp.getDefaultCalendar(); }
  catch(err){ return { error: "can't open the calendar: " + err.message }; }
  if(!cal) return { error: "couldn't find that calendar — share it with this Google account (Make changes to events) and check CALENDAR_ID" };

  const all = readBookings();                                   // fresh read: the event column may have just changed
  const sheet = getSheet(), cm = getColumns(sheet).map;
  const today = new Date(); today.setHours(0, 0, 0, 0);
  const out = { added: 0, updated: 0, removed: 0 };

  all.forEach(b => {
    const stored = String(b.calendarEvent || "");
    const eventId = stored.split("|")[0], oldSig = stored.split("|")[1] || "", bufferId = stored.split("|")[2] || "";
    const day = parseDay(b), mins = parseMinutes(b);
    const want = b.status === "approved" && day && day >= today;
    try{
      if(!want){
        if(eventId && b.status !== "approved"){                   // no longer approved → take it off the calendar
          const ev = cal.getEventById(eventId);
          if(ev) ev.deleteEvent();
          if(bufferId){ try{ const bf = cal.getEventById(bufferId); if(bf) bf.deleteEvent(); }catch(e){} }
          setCell(sheet, cm, "calendarEvent", b.row, "");
          out.removed++;
        }
        return;
      }
      const short = isBundle(b) || isConsult(b);
      const start = new Date(day.getFullYear(), day.getMonth(), day.getDate(), 0, mins === null ? 9 * 60 : mins);
      const end = new Date(start.getTime() + (short ? 30 : CALENDAR_HOURS * 60) * 60000);
      const title = (isBundle(b) ? "📦 " : isConsult(b) ? "📞 " : "💗 ") + (b.name || "Client") + " — " + (b.serviceLabel || "Ehiffect");
      const description = [
        "Phone: " + fmtPhone(b.phone), b.ig ? "IG: " + b.ig : "", b.email ? "Email: " + b.email : "",
        "Total: $" + (b.total === "" ? "?" : b.total) + "  ·  Deposit: " + (isPaid(b) ? "paid" : "NOT paid yet"),
        b.dealsUsed ? "Deals: " + b.dealsUsed : "", kitTier(b) !== "—" ? "Care kit: " + kitTier(b) : "",
        b.notes ? "Notes: " + b.notes : "", "(Bookings row " + b.row + ")"
      ].filter(Boolean).join("\n");
      const sig = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, [title, start.getTime(), end.getTime(), description, CALENDAR_REMINDERS.join(","), "before" + CALENDAR_BUFFER_MINUTES].join("§"))).slice(0, 12);
      let ev = null;
      if(eventId){ try{ ev = cal.getEventById(eventId); }catch(e){} }
      if(ev && sig === oldSig) return;                            // already up to date
      if(ev){
        ev.setTitle(title); ev.setTime(start, end); ev.setDescription(description);
        out.updated++;
      }else{
        ev = cal.createEvent(title, start, end, { description: description });
        out.added++;
      }
      try{ ev.removeAllReminders(); CALENDAR_REMINDERS.slice(0, 5).forEach(m => ev.addPopupReminder(m)); }catch(e){}
      // buffer block right before the appointment (styling appointments only, not pickups or consultations)
      let newBufferId = "";
      let bf = null;
      if(bufferId){ try{ bf = cal.getEventById(bufferId); }catch(e){} }
      if(CALENDAR_BUFFER_MINUTES > 0 && !short){
        const bStart = new Date(start.getTime() - CALENDAR_BUFFER_MINUTES * 60000);
        if(bf){ bf.setTime(bStart, start); bf.setDescription("Setup time before " + (b.name || "client") + "'s appointment."); }
        else{ bf = cal.createEvent("⏳ Buffer", bStart, start, { description: "Setup time before " + (b.name || "client") + "'s appointment." }); }
        try{ bf.removeAllReminders(); }catch(e){}
        newBufferId = bf.getId();
      }else if(bf){ bf.deleteEvent(); }
      setCell(sheet, cm, "calendarEvent", b.row, ev.getId() + "|" + sig + "|" + newBufferId);
    }catch(err){ out.error = "row " + b.row + ": " + err.message; }
  });
  return out;
}

// Menu item: rebuilds and jumps to the Client Updates tab.
function openClientUpdates(){
  const all = readBookings();
  if(ensureTokens(all)) all.splice(0, all.length, ...readBookings());
  writeUpdatesSheet(all);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setActiveSheet(ss.getSheetByName("Client Updates"));
}

// Menu item: rebuilds and jumps to the Hair Orders tab.
function openHairOrders(){
  writeHairSheet(readBookings());
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setActiveSheet(ss.getSheetByName("Hair Orders"));
}

// Menu item: makes a dedicated "Ehiffect Appointments" calendar, points the sync at it, and fills it
// with your approved bookings. Then you share it to the Google account you actually check.
function ensureEhiffectCalendar_(){
  const props = PropertiesService.getScriptProperties();
  let cal = null;
  const existing = props.getProperty("calendarId");
  if(existing){ try{ cal = CalendarApp.getCalendarById(existing); }catch(e){} }
  if(!cal){
    cal = CalendarApp.createCalendar("Ehiffect Appointments", { summary:"Approved bookings from your Ehiffect site", timeZone: Session.getScriptTimeZone() });
    try{ cal.setColor(CalendarApp.Color.PINK); }catch(e){}
    props.setProperty("calendarId", cal.getId());
  }
  return cal;
}
// What the admin site shows about the calendar (cheap: nothing here talks to Google Calendar).
function calendarInfo_(){
  let st = null; try{ st = JSON.parse(PropertiesService.getScriptProperties().getProperty("calendarStatus") || "null"); }catch(e){}
  return { on: !!CALENDAR_SYNC, own: !!calendarId_(), account: senderAddress_(), status: st };
}
function adminCalendar_(body){
  try{
    if(body && body.setup) ensureEhiffectCalendar_();
    const r = syncCalendar();
    let name = "";
    try{ const c = calendarId_() ? CalendarApp.getCalendarById(calendarId_()) : CalendarApp.getDefaultCalendar(); name = c ? c.getName() : ""; }catch(e){}
    return { ok: !r.error, error: r.error || "", added: r.added || 0, updated: r.updated || 0, removed: r.removed || 0, name: name, calendar: calendarInfo_() };
  }catch(err){ return { ok: false, error: String((err && err.message) || err), calendar: calendarInfo_() }; }
}

function createEhiffectCalendar(){
  const ui = SpreadsheetApp.getUi();
  const cal = ensureEhiffectCalendar_();
  const r = syncCalendar();
  const me = Session.getEffectiveUser().getEmail();
  ui.alert("Ehiffect Appointments calendar is ready ✓",
    (r && r.error ? "Heads up — the first sync had a problem: " + r.error + "\n\n" : "Your approved bookings are on it now, and new approvals will keep appearing automatically.\n\n") +
    "TO SEE IT ON YOUR OTHER GOOGLE ACCOUNT:\n" +
    "1. On a laptop, open calendar.google.com signed in as " + me + "\n" +
    "2. On the left, hover \"Ehiffect Appointments\" → ⋮ → Settings and sharing\n" +
    "3. Under \"Share with specific people\", click Add people → type your other email → choose \"See all event details\" → Send\n" +
    "4. Open the email on your other account and click the link to add the calendar.\n\n" +
    "It then shows up in your Google Calendar app on that account too.", ui.ButtonSet.OK);
}

// Run this once from the Apps Script editor (function dropdown -> authorizeAll -> Run) to give the script permission for
// Calendar, Gmail and Drive. It works from the editor (the menu items below only work from inside the sheet).
function authorizeAll(){
  try{ ensureCalendarTrigger_(); }catch(e){}
  const r = syncCalendar();
  let left = "?"; try{ left = MailApp.getRemainingDailyQuota(); }catch(e){ left = "problem: " + e.message; }
  try{ DriveApp.getRootFolder(); }catch(e){}
  console.log("CALENDAR: " + (r.error ? "PROBLEM: " + r.error : "OK (" + r.added + " added, " + r.updated + " changed, " + r.removed + " removed)") + "  |  EMAILS LEFT TODAY: " + left + "  |  SENDING FROM: " + senderAddress_());
}

// Menu item: runs the calendar sync now and tells you what happened.
function syncCalendarNow(){
  const ui = SpreadsheetApp.getUi();
  try{ ensureCalendarTrigger_(); }catch(e){}
  const r = syncCalendar();
  if(!r.error){
    ui.alert("Calendar synced ✓", r.added + " added, " + r.updated + " changed, " + r.removed + " removed.\n\nCalendar used: " +
      (calendarId_() ? "Ehiffect Appointments" : "the account that owns this sheet (default calendar)") + "\n\nOnly APPROVED bookings with a date from today onward are added.", ui.ButtonSet.OK);
    return;
  }
  let hint = "";
  if(/find that calendar|can't open/i.test(r.error))
    hint = "\n\nFIX: in the OTHER account's Google Calendar → Settings → your calendar → Share with specific people → add the account that owns this sheet with \"Make changes to events\". Also check CALENDAR_ID in Code.gs is exactly that account's email.";
  else if(/permission|authoriz|not allowed|access/i.test(r.error))
    hint = "\n\nFIX: in the Apps Script editor pick \"syncCalendarNow\" in the function dropdown, press Run, and click Allow on the Calendar permission screen. Then redeploy (Deploy → Manage deployments → pencil → New version → Deploy).";
  ui.alert("Calendar sync problem ⚠", r.error + hint, ui.ButtonSet.OK);
}

function getOrCreateSheet(name){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

// --- Safe display text. Older rows can hold real dates, or raw millisecond timestamps
//     like 1789652770960, so every value shown on a sheet passes through these. ---

function asText(v){                                   // "submitted at" style timestamps
  if(v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), "MM/dd/yyyy hh:mm a");
  if(typeof v === "number" && v > 1e11) return formatTimestamp(v);
  if(/^\d{12,13}$/.test(String(v))) return formatTimestamp(Number(v));
  return String(v === undefined || v === null ? "" : v);
}

function asDate(v){                                   // appointment date -> 09/23/2026
  if(v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), "MM/dd/yyyy");
  if(/^\d{4}-\d{2}-\d{2}/.test(String(v))) return formatDateStr(String(v).slice(0, 10));
  return String(v === undefined || v === null ? "" : v);
}

function asTime(v){                                   // appointment time -> 2:30 PM
  if(v instanceof Date) return timeFromDate(v);
  if(/^\d{1,2}:\d{2}$/.test(String(v))) return formatTimeStr(v);
  return String(v === undefined || v === null ? "" : v);
}

// Sheets stores a bare time as a date back in 1899, which can drift by a few minutes in
// some timezones. Appointments are on 15-minute steps, so snap back to the nearest one.
function timeFromDate(v){
  const tz = Session.getScriptTimeZone();
  const mins = Number(Utilities.formatDate(v, tz, "H")) * 60 + Number(Utilities.formatDate(v, tz, "m"));
  const snapped = Math.round(mins / 15) * 15;
  const h = Math.floor(snapped / 60) % 24, m = snapped % 60;
  return formatTimeStr(h + ":" + (m < 10 ? "0" + m : m));
}

function dealSummary(bookings){
  const counts = {};
  bookings.filter(isActive).forEach(b => dealsOf(b).forEach(d => counts[d] = (counts[d] || 0) + 1));
  return counts;
}

function buildClients(all){
  const groups = {};
  all.forEach(b => {
    const key = phoneKey(b.phone) || ("name:" + String(b.name).toLowerCase().trim());
    (groups[key] = groups[key] || []).push(b);
  });
  return Object.keys(groups).map(key => {
    const bs = groups[key];
    bs.sort((a, c) => bookedAt(a) - bookedAt(c));           // oldest → newest, however the Bookings tab is sorted
    const last = bs[bs.length - 1];
    const visits = bs.filter(b => b.status === "approved").length;
    const counts = dealSummary(bs);
    const used = Object.keys(counts).map(d => dealName_(d) + (counts[d] > 1 ? " ×" + counts[d] : ""));
    const oneTime = oneTimeDeals_().filter(d => counts[d]).map(d => dealName_(d));
    const ig = bs.map(b => b.ig).filter(Boolean).pop() || "";
    return {
      lastRow: bookedAt(last), name: last.name, phone: fmtPhone(last.phone), ig: ig,
      type: visits === 0 ? "Awaiting first visit" : visits === 1 ? "New client" : visits < LOYALTY_SURPRISE_EVERY ? "Returning" : "Regular",
      visits: visits, bookings: bs.length,
      deals: used.join(", ") || "—", oneTime: oneTime.join(", ") || "—",
      loyalty: visits === 0 ? "—" : visits % LOYALTY_SURPRISE_EVERY === 0 ? "Surprise gift due" : (LOYALTY_SURPRISE_EVERY - visits % LOYALTY_SURPRISE_EVERY) + " visits to go",
      lastBooking: asText(last.submittedAt) || "—"
    };
  }).sort((a, b) => b.lastRow - a.lastRow);
}

function styleHeaderRow(range){
  range.setBackground(COLORS.pink).setFontColor("#FFFFFF").setFontWeight("bold").setFontSize(10)
       .setVerticalAlignment("middle").setHorizontalAlignment("left");
}

function writeClientsSheet(clients){
  const sheet = getOrCreateSheet("Clients");
  const f = sheet.getFilter(); if(f) f.remove();
  sheet.setFrozenRows(0); sheet.setFrozenColumns(0);   // leftovers from older versions block merged banners
  sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns()).breakApart();
  sheet.clear();
  sheet.setHiddenGridlines(true);

  const headers = ["Client", "Phone", "Instagram", "Client type", "Visits", "Bookings", "Deals used", "One-time deals used", "Loyalty", "Last booking"];
  const W = headers.length, HEAD = 3;                 // header sits on row 3, data starts on row 4

  sheet.getRange(1, 1, 1, W).merge().setValue("Clients").setBackground(COLORS.ink).setFontColor(COLORS.cream)
       .setFontFamily("Cormorant Garamond").setFontSize(24).setFontWeight("bold").setVerticalAlignment("middle");
  sheet.getRange(2, 1, 1, W).merge()
       .setValue("Client type:  New client = 1 approved visit  ·  Returning = 2–4  ·  Regular = " + LOYALTY_SURPRISE_EVERY + "+  ·  Awaiting first visit = booked, nothing approved yet.  Visits only count approved bookings.")
       .setBackground(COLORS.cream).setFontColor(COLORS.muted).setFontSize(9).setWrap(true).setVerticalAlignment("middle");
  sheet.setRowHeight(1, 46); sheet.setRowHeight(2, 34);

  sheet.getRange(HEAD, 1, 1, W).setValues([headers]);
  styleHeaderRow(sheet.getRange(HEAD, 1, 1, W));
  sheet.setRowHeight(HEAD, 32);
  sheet.setFrozenRows(HEAD);

  if(clients.length){
    const n = clients.length, first = HEAD + 1;
    sheet.getRange(first, 2, n, 1).setNumberFormat("@");
    sheet.getRange(first, 1, n, W).setValues(clients.map(c =>
      [c.name, c.phone, c.ig, c.type, c.visits, c.bookings, c.deals, c.oneTime, c.loyalty, c.lastBooking]));
    sheet.getRange(first, 1, n, W).setFontSize(10).setVerticalAlignment("middle").setWrap(true)
         .setBackgrounds(clients.map((c, i) => new Array(W).fill(i % 2 ? COLORS.cream : "#FFFFFF")));
    sheet.getRange(first, 5, n, 2).setHorizontalAlignment("center");
    sheet.getRange(first, 1, n, 1).setFontWeight("bold");

    const typeColors = { "Awaiting first visit": COLORS.grey, "New client": COLORS.blush, "Returning": COLORS.green, "Regular": COLORS.gold };
    sheet.getRange(first, 4, n, 1).setBackgrounds(clients.map(c => [typeColors[c.type]])).setFontWeight("bold");
    clients.forEach((c, i) => {
      if(c.oneTime !== "—") sheet.getRange(first + i, 8).setBackground(COLORS.alertBg).setFontColor(COLORS.alertText).setFontWeight("bold");
      if(c.loyalty === "Surprise gift due") sheet.getRange(first + i, 9).setBackground(COLORS.gold).setFontWeight("bold");
    });
    sheet.getRange(HEAD, 1, n + 1, W).createFilter();
  }
  [170, 120, 130, 160, 60, 75, 220, 190, 130, 150].forEach((w, i) => sheet.setColumnWidth(i + 1, w));
  sheet.setTabColor(COLORS.muted);
}

// Every active booking's care-kit status in one place — tick "Kit packed" in the Bookings tab
// once you've prepped it; this tab refreshes to reflect that. Sorted so unpacked kits (the
// ones you should work on right now) float to the top.
function writeKitsSheet(all){
  const sheet = getOrCreateSheet("Kits");
  const f = sheet.getFilter(); if(f) f.remove();
  sheet.setFrozenRows(0); sheet.setFrozenColumns(0);
  sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns()).breakApart();
  sheet.clear();
  sheet.setHiddenGridlines(true);

  const headers = ["Client", "Phone", "Date", "Service", "Kit", "Comp", "Packed", "Shipped", "Status"];
  const W = headers.length, HEAD = 3;

  sheet.getRange(1, 1, 1, W).merge().setValue("Kits").setBackground(COLORS.ink).setFontColor(COLORS.cream)
       .setFontFamily("Cormorant Garamond").setFontSize(24).setFontWeight("bold").setVerticalAlignment("middle");
  sheet.getRange(2, 1, 1, W).merge()
       .setValue("Every pending/approved booking's care-kit status. Tick \"Kit packed\" in the Bookings tab once it's ready — unpacked kits stay pinned to the top here.")
       .setBackground(COLORS.cream).setFontColor(COLORS.muted).setFontSize(9).setWrap(true).setVerticalAlignment("middle");
  sheet.setRowHeight(1, 46); sheet.setRowHeight(2, 34);

  sheet.getRange(HEAD, 1, 1, W).setValues([headers]);
  styleHeaderRow(sheet.getRange(HEAD, 1, 1, W));
  sheet.setRowHeight(HEAD, 32);
  sheet.setFrozenRows(HEAD);

  const rows = all.filter(isActive).sort((a, b) => {
    const aWait = kitTier(a) !== "—" && !isPacked(a), bWait = kitTier(b) !== "—" && !isPacked(b);
    if(aWait !== bWait) return aWait ? -1 : 1;                 // unpacked kits first
    const da = parseDay(a), db = parseDay(b);
    return (da ? da.getTime() : 9e15) - (db ? db.getTime() : 9e15);
  });

  if(rows.length){
    const n = rows.length, first = HEAD + 1;
    sheet.getRange(first, 2, n, 1).setNumberFormat("@");
    sheet.getRange(first, 1, n, W).setValues(rows.map(b => {
      const tier = kitTier(b);
      return [b.name, fmtPhone(b.phone), asDate(b.date) || "—", b.serviceLabel, tier,
              isComp(b) ? "Yes" : "—", tier === "—" ? "—" : (isPacked(b) ? "Yes" : "No"),
              tier === "—" ? "—" : (isShipped(b) ? "Yes" : "No"), b.status];
    }));
    sheet.getRange(first, 1, n, W).setFontSize(10).setVerticalAlignment("middle").setWrap(true)
         .setBackgrounds(rows.map((b, i) => new Array(W).fill(i % 2 ? COLORS.cream : "#FFFFFF")));
    sheet.getRange(first, 1, n, 1).setFontWeight("bold");
    rows.forEach((b, i) => {
      const tier = kitTier(b);
      if(tier === "Luxury") sheet.getRange(first + i, 5).setBackground(COLORS.gold).setFontColor("#7A5C14").setFontWeight("bold");
      if(tier !== "—" && !isPacked(b)) sheet.getRange(first + i, 7).setBackground(COLORS.alertBg).setFontColor(COLORS.alertText).setFontWeight("bold");
      if(tier !== "—" && isPacked(b)) sheet.getRange(first + i, 7).setBackground(COLORS.green).setFontColor("#2F5C2B").setFontWeight("bold");
    });
    sheet.getRange(HEAD, 1, n + 1, W).createFilter();
  }else{
    sheet.getRange(HEAD + 1, 1).setValue("No pending or approved bookings right now.").setFontColor(COLORS.muted).setFontStyle("italic");
  }
  [150, 120, 100, 200, 90, 70, 90, 90, 100].forEach((w, i) => sheet.setColumnWidth(i + 1, w));
  sheet.setTabColor(COLORS.gold);
}

/* ================================================================
   HAIR ORDERS — every upcoming client you're buying hair for
   ================================================================ */

// True when YOU are supplying the hair: hair packages, braids/crochet where you provide hair, and bundle orders.
// "Service only" / "Installation only" / client-has-own-hair bookings are left out.
function needsHairFromMe(b){
  const s = String(b.serviceLabel || "");
  if(isBundle(b)) return true;
  if(/installation only|service only|client has own hair/i.test(s)) return false;
  return /synthetic hair|human hair|raw hair|needs hair provided|stylist providing hair/i.test(s);
}
function isHairOrdered(b){ return isTrue(b.hairOrdered); }

// The hair details, without the parts that don't matter for ordering.
// Squeeze-ins: booked on a day that already had someone. The site adds this tag to the service.
function isSqueeze(b){ return /SQUEEZE-IN REQUEST/i.test(String(b.serviceLabel || "")); }
// The service name a client should see (without your squeeze-in tag).
// The same name but easier to read in an email: "Sew-In, Human hair package, 2 bundles".
function plainService_(b){ return cleanService(b).replace(/\s+[—–]\s+/g, ", "); }
function cleanService(b){ return String(b.serviceLabel || "").replace(/\s*—\s*⚡ SQUEEZE-IN REQUEST.*$/, "").trim(); }

function hairDetails(b){
  return String(b.serviceLabel || "").replace(/\s*—\s*⚡ SQUEEZE-IN REQUEST.*$/, "").trim();
}

const HAIR_HEAD = 3;          // header row of the Hair Orders table
const HAIR_ORDERED_COL = 6;   // "Ordered?" checkbox column
const HAIR_ID_COL = 9;        // hidden booking id, so a tick always finds the right client

function writeHairSheet(all){
  const sheet = getOrCreateSheet("Hair Orders");
  const f = sheet.getFilter(); if(f) f.remove();
  sheet.setFrozenRows(0);
  sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns()).breakApart();
  sheet.clear();
  sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns()).clearDataValidations();   // old checkboxes
  sheet.setHiddenGridlines(true);

  const headers = ["Appointment", "Client", "Phone", "Hair to order", "Status", "Ordered?", "Ordered on", "Notes", "id"];
  const W = headers.length;
  const today = new Date(); today.setHours(0, 0, 0, 0);
  const rows = all.filter(b => isActive(b) && needsHairFromMe(b) && (!parseDay(b) || parseDay(b) >= today))
    .sort((a, b) => {
      if(isHairOrdered(a) !== isHairOrdered(b)) return isHairOrdered(a) ? 1 : -1;   // still need ordering first
      const da = parseDay(a), db = parseDay(b);
      return (da ? da.getTime() : 9e15) - (db ? db.getTime() : 9e15);              // then soonest appointment first
    });
  const toOrder = rows.filter(b => !isHairOrdered(b)).length;

  sheet.getRange(1, 1, 1, W - 1).merge().setValue("Hair Orders" + (rows.length ? "  —  " + toOrder + " still to order" : ""))
       .setBackground(COLORS.ink).setFontColor(COLORS.cream).setFontFamily("Cormorant Garamond").setFontSize(24).setFontWeight("bold").setVerticalAlignment("middle");
  sheet.getRange(2, 1, 1, W - 1).merge()
       .setValue("Upcoming clients you're getting hair for. Tick \"Ordered?\" once you've bought it — the date and time are saved automatically. Use the ▾ on \"Client\" to look up one person.")
       .setBackground(COLORS.cream).setFontColor(COLORS.muted).setFontSize(9).setWrap(true).setVerticalAlignment("middle");
  sheet.setRowHeight(1, 46); sheet.setRowHeight(2, 34);
  sheet.getRange(HAIR_HEAD, 1, 1, W).setValues([headers]);
  styleHeaderRow(sheet.getRange(HAIR_HEAD, 1, 1, W));
  sheet.setRowHeight(HAIR_HEAD, 32);
  sheet.setFrozenRows(HAIR_HEAD);

  if(rows.length){
    const n = rows.length, first = HAIR_HEAD + 1;
    sheet.getRange(first, 1, n, W).setNumberFormat("@");
    sheet.getRange(first, HAIR_ORDERED_COL, n, 1).setNumberFormat("General");
    sheet.getRange(first, 1, n, W).setValues(rows.map(b => [
      (asDate(b.date) || "—") + (b.time ? "  " + String(b.time) : ""), b.name, fmtPhone(b.phone), hairDetails(b), b.status,
      isHairOrdered(b), isHairOrdered(b) ? String(b.hairOrderedOn || "") : "", b.notes || "", String(b.id || "")
    ]));
    sheet.getRange(first, HAIR_ORDERED_COL, n, 1).insertCheckboxes();
    sheet.getRange(first, 1, n, W).setFontSize(10).setVerticalAlignment("middle").setWrap(true)
         .setBackgrounds(rows.map((b, i) => new Array(W).fill(i % 2 ? COLORS.cream : "#FFFFFF")));
    sheet.getRange(first, 2, n, 1).setFontWeight("bold");
    sheet.getRange(first, HAIR_ORDERED_COL, n, 1).setHorizontalAlignment("center");
    rows.forEach((b, i) => {
      const r = first + i;
      if(isHairOrdered(b)) sheet.getRange(r, HAIR_ORDERED_COL, 1, 2).setBackground(COLORS.green).setFontColor("#2F5C2B").setFontWeight("bold");
      else sheet.getRange(r, HAIR_ORDERED_COL, 1, 2).setBackground(COLORS.alertBg).setFontColor(COLORS.alertText);
      if(b.status === "pending") sheet.getRange(r, 5).setFontColor(COLORS.muted).setFontStyle("italic");
    });
    sheet.getRange(HAIR_HEAD, 1, n + 1, W - 1).createFilter();
  }else{
    sheet.getRange(HAIR_HEAD + 1, 1).setValue("No upcoming clients need hair from you right now.").setFontColor(COLORS.muted).setFontStyle("italic");
  }
  [130, 150, 115, 320, 90, 85, 150, 220, 40].forEach((w, i) => sheet.setColumnWidth(i + 1, w));
  sheet.hideColumns(HAIR_ID_COL);
  sheet.setTabColor(COLORS.pink);
}

// Ticking / unticking "Ordered?" on the Hair Orders tab saves it on the booking (with the date) and redraws the tab.
function handleHairEdit(sheet, row, col){
  if(row <= HAIR_HEAD || col !== HAIR_ORDERED_COL) return;
  const id = String(sheet.getRange(row, HAIR_ID_COL).getValue());
  const on = sheet.getRange(row, HAIR_ORDERED_COL).getValue() === true;
  if(!id) return;
  const bookings = getSheet(), cm = getColumns(bookings).map;
  const b = readBookings().find(x => String(x.id) === id);
  if(!b) return;
  setCell(bookings, cm, "hairOrdered", b.row, on);
  setCell(bookings, cm, "hairOrderedOn", b.row, on ? Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "MM/dd/yyyy h:mm a") : "");
  writeHairSheet(readBookings());
}

// Column widths shared by every table on the Dashboard (A–I).
const DASH_WIDTHS = [130, 150, 115, 230, 190, 230, 150, 110, 310];

// One titled table. Returns the next free row. `hl(row)` may return [[col, bg, fg], ...] to highlight cells.
function writeTable(sheet, startRow, title, headers, rows, emptyText, opts){
  opts = opts || {};
  sheet.getRange(startRow, 1).setValue(title).setFontFamily("Cormorant Garamond").setFontSize(18).setFontWeight("bold").setFontColor(COLORS.ink);
  sheet.setRowHeight(startRow, 34);
  const head = startRow + 1, w = headers.length;
  sheet.getRange(head, 1, 1, w).setValues([headers]);
  styleHeaderRow(sheet.getRange(head, 1, 1, w));
  sheet.setRowHeight(head, 28);
  if(!rows.length){
    sheet.getRange(head + 1, 1).setValue(emptyText).setFontColor(COLORS.muted).setFontStyle("italic");
    return head + 3;
  }
  const first = head + 1, n = rows.length;
  for(let c = 1; c <= w; c++) if(c !== opts.moneyCol) sheet.getRange(first, c, n, 1).setNumberFormat("@");   // keep dates/phones as typed
  sheet.getRange(first, 1, n, w).setValues(rows);
  sheet.getRange(first, 1, n, w).setFontSize(10).setVerticalAlignment("middle").setWrap(true)
       .setBackgrounds(rows.map((r, i) => new Array(w).fill(i % 2 ? COLORS.cream : "#FFFFFF")));
  if(opts.boldCol) sheet.getRange(first, opts.boldCol, n, 1).setFontWeight("bold");
  if(opts.moneyCol) sheet.getRange(first, opts.moneyCol, n, 1).setNumberFormat("$#,##0").setHorizontalAlignment("right");
  if(opts.hl) rows.forEach((r, i) => (opts.hl(r, i) || []).forEach(h =>
    sheet.getRange(first + i, h[0]).setBackground(h[1]).setFontColor(h[2]).setFontWeight("bold")));
  return first + n + 2;
}

function money(b){ return (b.total === "" || isNaN(Number(b.total))) ? String(b.total || "—") : Number(b.total); }

// Where the hidden "Open a booking" lookup data lives: far to the right, clear of the visible
// tables (A–I) and the chart helper cells (T onward).
const LOOK_COL = 40;
const LOOKUP_LIMIT = 500;

// Status pill colors (background, text) — same palette as the Bookings tab dropdown.
const STATUS_STYLE = {
  "pending": ["#F5E3B3", "#7A5C14"], "approved": ["#C9E3C6", "#2F5C2B"], "denied": ["#E9C9C9", "#7A2F2F"],
  "rescheduled": ["#D3E3F4", "#2F4C6E"], "no-show": ["#D6C9F0", "#4A3670"], "cancelled": ["#ECE7E4", "#8C7B7E"]
};

function isMoved(b){ return b.status === "denied" || b.status === "rescheduled" || b.status === "cancelled"; }

function whenOf(b){ return (asDate(b.date) + " " + asTime(b.time)).trim() || "—"; }

// What happened to the $ deposit on this booking, in plain words.
function depositText(b, dep){
  dep = depositFor_(b);
  if(isRefunded(b)) return "Refunded ✓";
  if(isPaid(b)){
    if(b.status === "denied" || b.status === "cancelled") return "Paid $" + dep + " — refund owed";
    if(b.status === "rescheduled") return "Paid $" + dep + " — carries to the new date";
    return "Paid ✓  $" + dep;
  }
  return "Not paid yet";
}

// "Grand total" = what the client still owes at the appointment: the booking total (the website
// already applied every deal) minus the deposit if it's been paid and not refunded.
// Denied / cancelled / rescheduled bookings owe nothing, so they show blank.
function grandTotalOf(b, dep){
  dep = depositFor_(b);
  if(isMoved(b)) return "";
  if(hasGrandOverride(b)) return Number(b.grandTotal);
  if(b.total === "" || isNaN(Number(b.total))) return "";
  const paidIn = isPaid(b) && !isRefunded(b) ? dep : 0;
  return Math.max(0, Number(b.total) - paidIn);
}

function bannerFor(b, dep){
  dep = depositFor_(b);
  const owed = isPaid(b) && !isRefunded(b);
  if(b.status === "denied")
    return "✖ DENIED — that day is open again on the website.  " + (owed ? "Deposit of $" + dep + " is owed back — tick \"Refund sent?\" on the Denied & Rescheduled tab once sent." : isRefunded(b) ? "Deposit already refunded ✓" : "No deposit was taken.");
  if(b.status === "rescheduled")
    return "↻ RESCHEDULED — the original day is open again on the website.  " + (owed ? "Their $" + dep + " deposit carries over to the new booking." : "No deposit was taken yet.");
  if(b.status === "cancelled")
    return "✖ CANCELLED — that day is open again on the website.  " + (owed ? "Deposit of $" + dep + " is owed back." : isRefunded(b) ? "Deposit refunded ✓" : "No deposit was taken.");
  if(b.status === "no-show") return "⚠ NO-SHOW — client didn't arrive.  " + (owed ? "$" + dep + " deposit kept." : "");
  if(b.status === "pending") return "⏳ PENDING — waiting on your reply.  That day is held for them on the website until you decide.";
  if(b.status === "approved") return "✓ APPROVED — " + (isPaid(b) ? "deposit paid, they're all set." : "deposit not marked paid yet.");
  return "";
}

function grandNote(b){
  return hasGrandOverride(b) ? "✎ changed by you — clear the box to go back to automatic" : "automatic: total − deposit paid · type a number to change it";
}

// "Today" / "Tomorrow" / "in 3 days" for a booking's date.
function relDay(b, today){
  const d = parseDay(b);
  if(!d) return "—";
  const n = Math.round((d.getTime() - today.getTime()) / 86400000);
  return n === 0 ? "Today" : n === 1 ? "Tomorrow" : n > 1 ? "in " + n + " days" : "was " + asDate(b.date);
}

const absRef = a1 => a1.replace(/^([A-Z]+)(\d+)$/, (m, c, r) => "$" + c + "$" + r);

function writeDashboardSheet(all, clients){
  const sheet = getOrCreateSheet("Dashboard");
  const settings = getSettings();
  const dep = settings.depositAmount;

  // Remember what you had open / chosen before the rebuild (the sheet is cleared and redrawn on every refresh).
  const readOld = a1 => { try{ return sheet.getRange(a1).getValue(); }catch(e){ return ""; } };
  const oldRev = readOld(DASH.REV);
  const showRevenue = oldRev === true;
  const prevView = String(readOld(DASH.VIEW));
  const prevPick = String(readOld(DASH.PICK));
  const prevKit = String(readOld(DASH.KPICK));
  const prevType = String(readOld(DASH.MAIL_TYPE)), prevSubject = String(readOld(DASH.MAIL_SUBJECT)), prevBody = String(readOld(DASH.MAIL_BODY));

  sheet.getCharts().forEach(c => sheet.removeChart(c));  // rebuilt below so refreshes don't stack duplicates
  sheet.setFrozenRows(0); sheet.setFrozenColumns(0);
  if(sheet.getMaxColumns() < HIDE_TO) sheet.insertColumnsAfter(sheet.getMaxColumns(), HIDE_TO - sheet.getMaxColumns());
  if(sheet.getMaxRows() < LOOKUP_LIMIT + 5) sheet.insertRowsAfter(sheet.getMaxRows(), LOOKUP_LIMIT + 5 - sheet.getMaxRows());
  const everything = sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns());
  everything.breakApart();
  sheet.clear();
  everything.clearDataValidations();                    // clear() leaves old checkboxes / dropdown arrows behind
  sheet.setConditionalFormatRules([]);
  sheet.setHiddenGridlines(true);
  sheet.setRowHeights(1, sheet.getMaxRows(), 21);       // clear() keeps old row heights, which would distort the new layout
  sheet.showRows(ROW.REV + 1, CHART_ROWS);              // re-hidden below when revenue is hidden
  DASH_WIDTHS.forEach((w, i) => sheet.setColumnWidth(i + 1, w));
  const tz = Session.getScriptTimeZone();
  const LAST = colLetter(DASH_WIDTHS.length);
  const WHITE = "#FFFFFF";
  const cfRules = [];                                   // all conditional formats, applied once at the end

  // ---------- numbers ----------
  const now = new Date();
  const today = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  const dayOf = b => { const d = parseDay(b); return d ? dayKey(d) : 99999999; };
  const byDay = (a, c) => dayOf(a) - dayOf(c) || (parseMinutes(a) || 0) - (parseMinutes(c) || 0);

  const pending = all.filter(b => b.status === "pending").sort((a, c) => {
    const ta = parseSubmitted(a.submittedAt), tc = parseSubmitted(c.submittedAt);
    return (ta ? ta.getTime() : 9e15) - (tc ? tc.getTime() : 9e15);           // oldest first = most urgent
  });
  const approvedAll = all.filter(b => b.status === "approved");
  const approvedList = approvedAll.filter(b => !isServiced(b)).sort(byDay);    // approved, not done yet, soonest first
  const overdue = pending.filter(b => waitInfo(b, settings.responseHours).overdue);
  const awaiting = approvedAll.filter(b => !isBundle(b) && !isPaid(b)).sort(byDay);
  const toRefund = all.filter(b => (b.status === "denied" || b.status === "cancelled") && isPaid(b) && !isRefunded(b));
  const moved = all.filter(isMoved).sort(byNewest);
  const bundles = all.filter(b => isBundle(b) && isActive(b)).sort(byDay);
  const warned = all.filter(b => isActive(b) && hasWarning(b));
  const alertList = warned.concat(toRefund);
  const kitOrdersAll = all.filter(b => isActive(b) && kitTier(b) !== "—");
  const toPack = kitOrdersAll.filter(b => !isPacked(b)).sort(byDay);
  const unshipped = kitOrdersAll.filter(b => !isShipped(b)).length;
  const luxury = toPack.filter(b => kitTier(b) === "Luxury").length;
  const mini = toPack.filter(b => kitTier(b) === "Mini").length;
  const newest = all.slice().sort(byNewest);            // newest booking first

  // What you actually received counts, when you've typed it in; otherwise the booking total.
  const numeric = b => hasReceived(b) ? Number(b.amountPaid) : (isNaN(Number(b.total)) ? 0 : Number(b.total));
  const monday = new Date(today.getTime() - ((today.getDay() + 6) % 7) * 86400000);
  const weeks = [];
  for(let k = 7; k >= 0; k--){
    const start = new Date(monday.getTime() - k * 7 * 86400000);
    const end = new Date(start.getTime() + 7 * 86400000);
    const sum = approvedAll.filter(b => { const d = parseDay(b); return d && d >= start && d < end; }).reduce((s, b) => s + numeric(b), 0);
    weeks.push({ label: Utilities.formatDate(start, tz, "MMM d") + " – " + Utilities.formatDate(new Date(end.getTime() - 86400000), tz, "MMM d"), sum: sum });
  }
  const kitLabel = b => kitTier(b) === "—" ? "—" : kitTier(b) + (isComp(b) ? " (comp)" : "");
  const kitProgress = b => kitTier(b) === "—" ? "—" : (isPacked(b) ? "packed" : "not packed") + "  ·  " + (isShipped(b) ? "shipped" : "not shipped");
  const servicedText = b => isServiced(b) ? "Serviced" + (b.servicedOn ? " on " + asDate(b.servicedOn) : " ✓") : "Not serviced yet";

  // Are the click-to-save ticks and the status-dropdown emails switched on? (Needs the one-time setup.)
  let autoNote = "";
  try{
    const on = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === "handleSheetEdit");
    autoNote = on ? "   ·   ✓ ticks & emails are ON" : "   ·   ⚠ ticks & emails are OFF — menu Ehiffect → Turn on approval emails";
  }catch(e){ /* no permission to check — say nothing */ }
  if(CALENDAR_SYNC){
    try{
      const cs = JSON.parse(PropertiesService.getScriptProperties().getProperty("calendarStatus") || "null");
      autoNote += cs ? (cs.ok ? "   ·   📅 calendar synced " + cs.at : "   ·   ⚠ calendar NOT syncing — menu Ehiffect → Sync approved bookings to Google Calendar shows why")
                     : "   ·   📅 calendar: not run yet — menu Ehiffect → Sync approved bookings to Google Calendar";
    }catch(e){}
  }

  try{
    const from = senderAddress_();
    if(from) autoNote += from.toLowerCase() === BUSINESS_EMAIL.toLowerCase() ? "   ·   ✉ emails send from " + from + " ✓"
                                                                           : "   ·   ⚠ emails send from " + from + " (not " + BUSINESS_EMAIL + ")";
    const lb = PropertiesService.getScriptProperties().getProperty("lastBackup");
    autoNote += lb ? "   ·   💾 last backup " + lb : "   ·   ⚠ no backup yet — menu Ehiffect → Back up the sheet now";
  }catch(e){}

  // ---------- header ----------
  sheet.getRange("A1:" + LAST + "1").merge().setValue("EHIFFECT").setBackground(COLORS.cream).setFontColor(COLORS.ink)
       .setFontFamily("Cormorant Garamond").setFontSize(30).setFontWeight("bold").setVerticalAlignment("middle").setHorizontalAlignment("center");
  sheet.getRange("A2:" + LAST + "2").merge()
       .setValue("UNCOMPLICATED & AT YOUR SERVICE   ·   updated " + Utilities.formatDate(now, tz, "MMM d, h:mm a") + autoNote)
       .setBackground(COLORS.cream).setFontColor(autoNote.indexOf("⚠") !== -1 ? COLORS.alertText : COLORS.muted)
       .setFontSize(9).setFontWeight("bold").setHorizontalAlignment("center").setVerticalAlignment("middle");
  sheet.setRowHeight(1, 50); sheet.setRowHeight(2, 22); sheet.setRowHeight(3, 10);

  // ---------- stat tiles: six boxes spanning the full width. Click one to list who's in it (see onSelectionChange). ----------
  const tileInfo = {
    "Approved":         { label: "APPROVED",         value: approvedList.length, cap: "booked, not serviced yet" },
    "Pending":          { label: "PENDING",          value: pending.length,      cap: "waiting on you" },
    "Overdue replies":  { label: "OVER " + settings.responseHours + "H", value: overdue.length, cap: "reply is overdue", alert: overdue.length > 0 },
    "Awaiting deposit": { label: "AWAITING DEPOSIT", value: awaiting.length,     cap: "approved, deposit not paid" },
    "Kits to pack":     { label: "KITS TO PACK",     value: toPack.length,       cap: luxury + " luxury  ·  " + mini + " mini  ·  " + unshipped + " not shipped" },
    "Alerts":           { label: "ALERTS",           value: alertList.length,
                          cap: "warnings" + (toRefund.length ? "  ·  " + toRefund.length + " refund(s) owed" : ""), alert: alertList.length > 0 }
  };
  TILE_DEFS.forEach(def => {
    const t = tileInfo[def.key], c1 = def.span[0], c2 = def.span[1], w = c2 - c1 + 1;
    const frame = t.alert ? COLORS.alertText : COLORS.pink;
    for(let r = 4; r <= 6; r++) if(w > 1) sheet.getRange(r, c1, 1, w).merge();
    sheet.getRange(4, c1, 3, w).setBackground(t.alert ? COLORS.alertBg : WHITE).setHorizontalAlignment("center").setVerticalAlignment("middle")
         .setBorder(true, true, true, true, false, false, frame, SpreadsheetApp.BorderStyle.SOLID);
    sheet.getRange(4, c1).setValue(t.label).setFontSize(9).setFontWeight("bold").setFontColor(t.alert ? COLORS.alertText : COLORS.muted);
    sheet.getRange(5, c1).setValue(t.value).setNumberFormat("0").setFontFamily("Cormorant Garamond").setFontSize(30)
         .setFontWeight("bold").setFontColor(t.alert ? COLORS.alertText : COLORS.pink);
    sheet.getRange(6, c1).setValue(t.cap).setFontSize(9).setFontColor(t.alert ? COLORS.alertText : COLORS.muted).setWrap(true).setHorizontalAlignment("center");
  });
  sheet.setRowHeight(4, 26); sheet.setRowHeight(5, 50); sheet.setRowHeight(6, 34); sheet.setRowHeight(7, 14);

  // ---------- DETAILS LIST (rows 8–22): whichever box you clicked (or picked), who's in it ----------
  const depShort = b => isRefunded(b) ? "Refunded" : isPaid(b) ? "Paid ✓" : "Not paid";
  const totStr = b => (b.total === "" || isNaN(Number(b.total))) ? "—" : "$" + Number(b.total).toLocaleString("en-US");
  const alertsOf = b => [b.dealAlert, b.checks].filter(Boolean).join(" · ") || "—";
  const mk = (b, first, note) => [first, b.name || "—", fmtPhone(b.phone) || "—", b.serviceLabel || "—", whenOf(b), b.dealsUsed || "—", depShort(b), totStr(b), note || "—"];
  const HEAD = ["Status", "Client", "Phone", "Hairstyle / service", "Date & time", "Deals applied", "Deposit", "Total", "Note"];
  const withHead = (first, note) => { const h = HEAD.slice(); h[0] = first; h[8] = note; return h; };
  const counts = dealSummary(all);
  const viewDefs = {
    "Approved":            { head: withHead("When", "Care kit"),
                             rows: approvedList.map(b => [b, mk(b, relDay(b, today), kitProgress(b))]) },
    "Pending":             { head: withHead("Waiting", "Alerts"),
                             rows: pending.map(b => [b, mk(b, waitInfo(b, settings.responseHours).text, alertsOf(b))]) },
    "Overdue replies":     { head: withHead("Waiting", "Alerts"),
                             rows: overdue.map(b => [b, mk(b, waitInfo(b, settings.responseHours).text, alertsOf(b))]) },
    "Awaiting deposit":    { head: withHead("When", "Text to send"),
                             rows: awaiting.map(b => [b, mk(b, relDay(b, today), messageFor(b, dep))]) },
    "Kits to pack":        { head: withHead("Kit", "Progress"),
                             rows: toPack.map(b => [b, mk(b, kitLabel(b), kitProgress(b))]) },
    "Alerts":              { head: withHead("Status", "What's wrong"),
                             rows: alertList.map(b => [b, mk(b, b.status, toRefund.indexOf(b) !== -1 ? "Refund owed: $" + depositFor_(b) + " deposit" : alertsOf(b))]) },
    "Latest bookings":     { head: withHead("Status", "Booked"),
                             rows: newest.slice(0, 15).map(b => [b, mk(b, b.status, asText(b.submittedAt) || "—")]) },
    "Refunds owed":        { head: withHead("Status", "Next step"),
                             rows: toRefund.map(b => [b, mk(b, b.status, "Send back $" + depositFor_(b) + ", then tick Refund sent? on the Denied & Rescheduled tab")]) },
    "Denied / rescheduled":{ head: withHead("Status", "Deposit"),
                             rows: moved.map(b => [b, mk(b, b.status, depositText(b, dep))]) },
    "Bundle orders":       { head: withHead("Status", "Text to send"),
                             rows: bundles.map(b => [b, mk(b, b.status, messageFor(b, dep))]) },
    "Deals used":          { head: ["Deal", "Times used", "Type", "", "", "", "", "", ""],
                             rows: Object.keys(DEAL_NAMES).map(k => [null, [DEAL_NAMES[k], String(counts[k] || 0), ONE_TIME_DEALS.indexOf(k) !== -1 ? "One-time" : "Any time", "", "", "", "", "", ""]]) }
  };
  const viewRows = [], headRows = [];
  VIEW_KEYS.forEach(key => {
    headRows.push([key].concat(viewDefs[key].head));
    viewDefs[key].rows.slice(0, 60).forEach(r => viewRows.push([key].concat(r[1], [r[0] ? bookingLabel(r[0]) : ""])));
  });
  sheet.getRange(2, VIEW_COL, viewRows.length, 11).setNumberFormat("@");
  sheet.getRange(2, VIEW_COL, viewRows.length, 11).setValues(viewRows);
  sheet.getRange(1, VIEW_COL + 11).setValue(viewRows.length);
  sheet.getRange(2, HEAD_COL, headRows.length, 10).setNumberFormat("@");
  sheet.getRange(2, HEAD_COL, headRows.length, 10).setValues(headRows);

  const VK = colLetter(VIEW_COL), VK1 = colLetter(VIEW_COL + 1), VK9 = colLetter(VIEW_COL + 9), vN = viewRows.length + 1;
  const keyRange = "$" + VK + "$2:$" + VK + "$" + vN;
  const viewCell = absRef(DASH.VIEW);
  const defaultView = VIEW_KEYS.indexOf(prevView) !== -1 ? prevView : (pending.length ? "Pending" : "Approved");

  sheet.getRange("A" + ROW.VIEW).setValue("Details  ▸").setFontFamily("Cormorant Garamond").setFontSize(18).setFontWeight("bold").setFontColor(COLORS.ink).setVerticalAlignment("middle");
  sheet.getRange("B" + ROW.VIEW + ":D" + ROW.VIEW).merge().setValue(defaultView)
       .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(VIEW_KEYS, true).setAllowInvalid(false).build())
       .setBackground(COLORS.blush).setFontColor(COLORS.pink).setFontWeight("bold").setFontSize(11).setVerticalAlignment("middle").setHorizontalAlignment("left")
       .setBorder(true, true, true, true, false, false, COLORS.pink, SpreadsheetApp.BorderStyle.SOLID);
  sheet.getRange("E" + ROW.VIEW + ":" + LAST + ROW.VIEW).merge()
       .setValue("◂ click a box above, or pick a list here  ·  then click anyone in the list to open their booking below")
       .setFontSize(9).setFontColor(COLORS.muted).setFontStyle("italic").setVerticalAlignment("middle");
  sheet.setRowHeight(ROW.VIEW, 36);

  for(let i = 0; i < 9; i++)
    sheet.getRange(ROW.HEAD, i + 1).setFormula("=IFERROR(VLOOKUP(" + viewCell + ",$" + colLetter(HEAD_COL) + "$2:$" + colLetter(HEAD_COL + 9) + "$" + (headRows.length + 1) + "," + (i + 2) + ",FALSE),\"\")");
  styleHeaderRow(sheet.getRange(ROW.HEAD, 1, 1, 9));
  sheet.setRowHeight(ROW.HEAD, 26);
  sheet.getRange(ROW.TOP, 1).setFormula("=IFERROR(ARRAY_CONSTRAIN(FILTER($" + VK1 + "$2:$" + VK9 + "$" + vN + "," + keyRange + "=" + viewCell + ")," + ROW.N + ",9),\"\")");
  const listBody = sheet.getRange(ROW.TOP, 1, ROW.N, 9);
  listBody.setFontSize(10).setVerticalAlignment("middle").setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP)
          .setBackgrounds(Array.from({ length: ROW.N }, (_, i) => new Array(9).fill(i % 2 ? COLORS.cream : WHITE)));
  sheet.getRange(ROW.TOP, 2, ROW.N, 1).setFontWeight("bold");
  sheet.getRange(ROW.TOP, 8, ROW.N, 1).setHorizontalAlignment("right");
  sheet.getRange(ROW.TOP, 1, ROW.N, 9).setBorder(null, true, true, true, false, false, COLORS.pink, SpreadsheetApp.BorderStyle.SOLID);
  for(let i = 0; i < ROW.N; i++) sheet.setRowHeight(ROW.TOP + i, 24);
  const listCol = (col, text, bg, fg) => cfRules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(text)
    .setBackground(bg).setFontColor(fg).setBold(true).setRanges([sheet.getRange(ROW.TOP, col, ROW.N, 1)]).build());
  Object.keys(STATUS_STYLE).forEach(st => listCol(1, st, STATUS_STYLE[st][0], STATUS_STYLE[st][1]));
  listCol(7, "Paid ✓", COLORS.green, "#2F5C2B"); listCol(7, "Not paid", COLORS.alertBg, COLORS.alertText); listCol(7, "Refunded", COLORS.green, "#2F5C2B");
  sheet.getRange(ROW.TOP + ROW.N, 1, 1, 9).merge()
       .setFormula("=IF(COUNTIF(" + keyRange + "," + viewCell + ")=0,\"Nothing here right now ✓\",IF(COUNTIF(" + keyRange + "," + viewCell + ")>" + ROW.N +
                   ",\"Showing the first " + ROW.N + " of \"&COUNTIF(" + keyRange + "," + viewCell + ")&\" — the Bookings tab has everyone\",\"\"))")
       .setFontSize(9).setFontColor(COLORS.muted).setFontStyle("italic").setVerticalAlignment("middle");
  sheet.setRowHeight(ROW.TOP + ROW.N, 22); sheet.setRowHeight(ROW.TOP + ROW.N + 1, 14);

  // ---------- OPEN A BOOKING: pick a booking, see and update everything about it ----------
  // The picker is a plain dropdown; the read-only fields are formulas reading a hidden table, so they update
  // instantly. The ticks / boxes on the right are saved to Bookings by handleSheetEdit when you click or type.
  const o = ROW.OPEN, c0 = o + 3;
  const lookList = newest.slice(0, LOOKUP_LIMIT);
  const n = lookList.length;
  const L = off => colLetter(LOOK_COL + off);
  const MATCH_CELL = "$" + L(20) + "$1", STATUS_CELL = "$" + L(21) + "$1";
  const pickCell = absRef(DASH.PICK);

  sheet.getRange("A" + o).setValue("Open a booking").setFontFamily("Cormorant Garamond").setFontSize(18).setFontWeight("bold").setFontColor(COLORS.ink);
  sheet.setRowHeight(o, 34);
  sheet.getRange("A" + (o + 1)).setValue("Pick a client ▸").setFontSize(10).setFontWeight("bold").setFontColor(COLORS.muted).setVerticalAlignment("middle");
  sheet.setRowHeight(o + 1, 34);
  let emailRow = null;                                   // set below when there are bookings

  if(n === 0){
    sheet.getRange("B" + (o + 1) + ":I" + (o + 1)).merge().setValue("No bookings yet — they'll show up here as soon as one comes in.")
         .setFontColor(COLORS.muted).setFontStyle("italic").setVerticalAlignment("middle");
  }else{
    const lookHeaders = ["label", "name", "phone", "ig", "email", "service", "when", "deals", "kit", "notes", "status", "total", "deposit", "grand",
                         "booked", "banner", "serviced", "kitProgress", "rowTag", "lastEmail"];
    const lookRows = lookList.map(b => [
      bookingLabel(b),
      b.name || "—", fmtPhone(b.phone) || "—", b.ig || "—", b.email || "—", b.serviceLabel || "—", whenOf(b),
      b.dealsUsed || "None", kitLabel(b), b.notes || "—", b.status || "—", money(b), depositText(b, dep), grandTotalOf(b, dep),
      asText(b.submittedAt) || "—", bannerFor(b, dep), servicedText(b), kitProgress(b), "#" + b.row,
      b.lastEmail ? String(b.lastEmail) : "No email sent from the sheet yet"
    ]);
    const moneyCols = [11, 13];                          // everything else is stored as plain text so Sheets can't reinterpret it
    for(let off = 0; off < lookHeaders.length; off++) if(moneyCols.indexOf(off) === -1) sheet.getRange(2, LOOK_COL + off, n, 1).setNumberFormat("@");
    sheet.getRange(1, LOOK_COL, 1, lookHeaders.length).setValues([lookHeaders]);
    sheet.getRange(2, LOOK_COL, n, lookHeaders.length).setValues(lookRows);

    // Keep the booking that was open before this refresh (matched by its #row, since the label includes status).
    const prevRow = (prevPick.match(/^#(\d+)/) || [])[1];
    const kept = prevRow ? lookRows.map(r => r[0]).filter(l => l.indexOf("#" + prevRow + " ·") === 0)[0] : "";
    const openLabel = kept || lookRows[0][0];
    const openRow = Number((openLabel.match(/^#(\d+)/) || [])[1]);
    const openBooking = lookList.filter(b => b.row === openRow)[0];
    sheet.getRange("B" + (o + 1) + ":E" + (o + 1)).merge().setValue(openLabel)
         .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInRange(sheet.getRange(2, LOOK_COL, n, 1), true).setAllowInvalid(true).build())
         .setBackground(COLORS.blush).setFontColor(COLORS.pink).setFontWeight("bold").setFontSize(11)
         .setVerticalAlignment("middle").setHorizontalAlignment("left")
         .setBorder(true, true, true, true, false, false, COLORS.pink, SpreadsheetApp.BorderStyle.SOLID);
    sheet.getRange("F" + (o + 1) + ":I" + (o + 1)).merge().setValue("Newest first · the # is the row number in Bookings · includes denied & rescheduled ones")
         .setFontSize(9).setFontColor(COLORS.muted).setFontStyle("italic").setVerticalAlignment("middle").setWrap(true);

    const colRef = off => "$" + L(off) + "$2:$" + L(off) + "$" + (n + 1);
    sheet.getRange(1, LOOK_COL + 20).setFormula("=IFERROR(MATCH(" + pickCell + "," + colRef(0) + ",0),0)");
    sheet.getRange(1, LOOK_COL + 21).setFormula("=IF(" + MATCH_CELL + "=0,\"\",INDEX(" + colRef(10) + "," + MATCH_CELL + "))");
    const pull = off => "=IF(" + MATCH_CELL + "=0,\"—\",INDEX(" + colRef(off) + "," + MATCH_CELL + "))";

    // status banner — the first thing you see for a denied / rescheduled booking
    sheet.getRange("A" + (o + 2) + ":" + LAST + (o + 2)).merge()
         .setFormula("=IF(" + MATCH_CELL + "=0,\"Pick a booking above to see everything about it.\",INDEX(" + colRef(15) + "," + MATCH_CELL + "))")
         .setBackground(COLORS.cream).setFontColor(COLORS.ink).setFontWeight("bold").setFontSize(11)
         .setVerticalAlignment("middle").setHorizontalAlignment("left").setWrap(true);
    sheet.setRowHeight(o + 2, 38);

    // details card. Left + middle blocks: read-only facts. Right block: your ticks and boxes.
    const facts = [   // [label, data offset] for the left block and the middle block of each row
      [["Client", 1], ["Hairstyle", 5]],
      [["Phone", 2], ["Date & time", 6]],
      [["Instagram", 3], ["Deals applied", 7]],
      [["Email", 4], ["Status", 10]],
      [["Booked on", 14], ["Notes", 9]],
      [["Care kit", 8], ["Kit progress", 17]],
      [["Bookings row", 18], ["", -1]]
    ];
    facts.forEach((fr, i) => {
      const r = c0 + i;
      [[fr[0], 1, 2, 3], [fr[1], 4, 5, 6]].forEach(blk => {
        const f = blk[0], lc = blk[1], v1 = blk[2], v2 = blk[3];
        sheet.getRange(r, lc).setValue(f[0]).setFontSize(9).setFontWeight("bold").setFontColor(COLORS.muted).setVerticalAlignment("middle").setBackground(WHITE);
        const val = sheet.getRange(r, v1, 1, v2 - v1 + 1).merge().setBackground(WHITE)
          .setFontSize(11).setFontColor(COLORS.ink).setVerticalAlignment("middle").setHorizontalAlignment("left").setWrap(true);
        if(f[1] >= 0) val.setFormula(pull(f[1]));
        if(f[1] === 1) val.setFontWeight("bold");
      });
      sheet.setRowHeight(r, i === 0 ? 40 : 28);
    });

    const rightRows = [   // [label, kind] — in card order
      ["Total after deals", "total"], ["Deposit paid?  ▸", "tick"], ["GRAND TOTAL  ▸", "grand"],
      ["Money received  ▸", "recv"], ["Serviced?  ▸", "tick"], ["Kit packed?  ▸", "tick"], ["Kit shipped?  ▸", "tick"]
    ];
    rightRows.forEach((rr, i) => {
      const r = c0 + i;
      sheet.getRange(r, 7).setValue(rr[0]).setFontSize(10).setFontWeight("bold").setVerticalAlignment("middle").setHorizontalAlignment("right")
           .setFontColor(rr[1] === "total" ? COLORS.muted : COLORS.pink).setBackground(WHITE);
      sheet.getRange(r, 8).setBackground(rr[1] === "total" ? WHITE : COLORS.blush).setHorizontalAlignment("center").setVerticalAlignment("middle");
      sheet.getRange(r, 9).setFontSize(9).setFontColor(COLORS.muted).setVerticalAlignment("middle").setHorizontalAlignment("left").setBackground(WHITE).setWrap(true);
    });
    const tick = (a1, on) => sheet.getRange(a1).insertCheckboxes().setValue(!!on);
    sheet.getRange("H" + c0).setFormula(pull(11)).setNumberFormat("$#,##0").setFontWeight("bold").setFontSize(11).setFontColor(COLORS.ink);
    sheet.getRange("I" + c0).setValue("deals already applied");
    tick(DASH.DEP, openBooking && isPaid(openBooking));
    sheet.getRange("I" + (c0 + 1)).setFormula(pull(12));
    sheet.getRange(DASH.GRAND).setValue(openBooking ? grandTotalOf(openBooking, dep) : "").setNumberFormat("$#,##0.00")
         .setFontFamily("Cormorant Garamond").setFontSize(16).setFontWeight("bold").setFontColor(COLORS.pink);
    sheet.getRange(DASH.GRAND_NOTE).setValue(openBooking ? grandNote(openBooking) : "");
    sheet.getRange(DASH.RECV).setValue(openBooking && hasReceived(openBooking) ? Number(openBooking.amountPaid) : "")
         .setNumberFormat("$#,##0.00").setFontWeight("bold").setFontColor(COLORS.pink).setFontSize(11)
         .setDataValidation(SpreadsheetApp.newDataValidation().requireNumberGreaterThanOrEqualTo(0).setAllowInvalid(false)
           .setHelpText("Type the total you actually received from this client (deposit + everything else). Clear the cell to remove it.").build());
    const totalAt = "INDEX(" + colRef(11) + "," + MATCH_CELL + ")", recvAbs = absRef(DASH.RECV);
    sheet.getRange("I" + (c0 + 3)).setFormula("=IFERROR(IF(OR(" + MATCH_CELL + "=0," + recvAbs + "=\"\"),\"what you actually earned from this client — type it here\",IF(" + recvAbs + ">" + totalAt + ",\"+$\"&TEXT(" + recvAbs + "-" + totalAt + ",\"#,##0.##\")&\" extra / tip\",IF(" + recvAbs + "<" + totalAt + ",\"$\"&TEXT(" + totalAt + "-" + recvAbs + ",\"#,##0.##\")&\" short of the total\",\"✓ exactly the total\"))),\"\")");
    tick(DASH.SERV, openBooking && isServiced(openBooking));
    sheet.getRange("I" + (c0 + 4)).setFormula(pull(16));
    tick(DASH.PACK, openBooking && isPacked(openBooking));
    sheet.getRange("I" + (c0 + 5)).setFormula(pull(8));
    tick(DASH.SHIP, openBooking && isShipped(openBooking));
    sheet.getRange("I" + (c0 + 6)).setFormula(pull(17));
    sheet.getRange("A" + c0 + ":" + LAST + (c0 + 6)).setBorder(true, true, true, true, false, false, COLORS.pink, SpreadsheetApp.BorderStyle.SOLID);
    sheet.setRowHeight(c0 + 2, 40);

    // color the banner + the Status field by the opened booking's status
    const bannerRange = sheet.getRange("A" + (o + 2) + ":" + LAST + (o + 2)), statusField = sheet.getRange("E" + (c0 + 3) + ":F" + (c0 + 3));
    Object.keys(STATUS_STYLE).forEach(s => cfRules.push(SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied("=" + STATUS_CELL + "=\"" + s + "\"")
      .setBackground(STATUS_STYLE[s][0]).setFontColor(STATUS_STYLE[s][1]).setBold(true)
      .setRanges([bannerRange, statusField]).build()));

    // ---------- SEND AN EMAIL: a ready-made template you can edit, then tick to send ----------
    const m = ROW.MAIL;
    sheet.setRowHeight(m - 1, 14);
    sheet.getRange("A" + m).setValue("Send an email").setFontFamily("Cormorant Garamond").setFontSize(18).setFontWeight("bold").setFontColor(COLORS.ink);
    sheet.getRange("C" + m + ":I" + m).merge().setValue("Goes to the client picked above. Choose a template, tweak the words if you like, then tick \"SEND NOW\".")
         .setFontSize(9).setFontColor(COLORS.muted).setFontStyle("italic").setVerticalAlignment("middle");
    sheet.setRowHeight(m, 34);
    const sameBooking = openBooking && prevRow && Number(prevRow) === openBooking.row && prevBody.trim() && EMAIL_TYPES.indexOf(prevType) !== -1;
    const mailType = sameBooking ? prevType : defaultEmailType(openBooking);
    const mail = sameBooking ? { subject: prevSubject, body: prevBody } : emailTemplate(mailType, openBooking, dep);
    const lab = (a1, text) => sheet.getRange(a1).setValue(text).setFontSize(9).setFontWeight("bold").setFontColor(COLORS.muted).setVerticalAlignment("middle");
    lab("A" + (m + 1), "Template  ▸");
    sheet.getRange("B" + (m + 1) + ":C" + (m + 1)).merge().setValue(mailType)
         .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(EMAIL_TYPES, true).setAllowInvalid(false).build())
         .setBackground(COLORS.blush).setFontColor(COLORS.pink).setFontWeight("bold").setVerticalAlignment("middle")
         .setBorder(true, true, true, true, false, false, COLORS.pink, SpreadsheetApp.BorderStyle.SOLID);
    lab("D" + (m + 1), "Subject  ▸");
    sheet.getRange("E" + (m + 1) + ":I" + (m + 1)).merge().setValue(mail.subject).setFontSize(11).setFontWeight("bold").setFontColor(COLORS.ink).setVerticalAlignment("middle").setBackground(WHITE)
         .setBorder(true, true, true, true, false, false, COLORS.pink, SpreadsheetApp.BorderStyle.SOLID);
    lab("A" + (m + 2), "Message  ▸");
    sheet.getRange("A" + (m + 2)).setVerticalAlignment("top");
    sheet.getRange("B" + (m + 2) + ":I" + (m + 2)).merge().setValue(mail.body).setFontSize(10).setFontColor(COLORS.ink).setWrap(true).setVerticalAlignment("top").setBackground(WHITE)
         .setBorder(true, true, true, true, false, false, COLORS.pink, SpreadsheetApp.BorderStyle.SOLID);
    lab("A" + (m + 3), "To  ▸");
    sheet.getRange("B" + (m + 3) + ":F" + (m + 3)).merge().setFormula(pull(4)).setFontSize(11).setFontColor(COLORS.ink).setVerticalAlignment("middle");
    sheet.getRange("G" + (m + 3)).setValue("SEND NOW  ▸").setFontSize(10).setFontWeight("bold").setFontColor(COLORS.pink).setHorizontalAlignment("right").setVerticalAlignment("middle");
    sheet.getRange(DASH.SEND).insertCheckboxes().setValue(false).setBackground(COLORS.blush).setHorizontalAlignment("center").setVerticalAlignment("middle")
         .setBorder(true, true, true, true, false, false, COLORS.pink, SpreadsheetApp.BorderStyle.SOLID);
    sheet.getRange(DASH.SEND_NOTE).setFontSize(9).setFontColor(COLORS.muted).setFontStyle("italic").setVerticalAlignment("middle").setWrap(true);
    sheet.setRowHeight(m + 1, 30); sheet.setRowHeight(m + 2, 190); sheet.setRowHeight(m + 3, 30);
    // permanent record of the last email sent for this booking (survives refreshes)
    lab("A" + (m + 4), "Last email  ▸");
    sheet.getRange("B" + (m + 4) + ":I" + (m + 4)).merge().setFormula(pull(19)).setFontSize(10).setFontWeight("bold").setFontColor(COLORS.ink).setVerticalAlignment("middle");
    sheet.setRowHeight(m + 4, 26);
    emailRow = m;
  }
  if(emailRow === null) sheet.setRowHeight(ROW.MAIL + 4, 14);
  sheet.setRowHeight(ROW.MAIL + 5, 14);

  // ---------- KITS: pick someone who ordered a kit; tick Packed / Shipped ----------
  const k = ROW.KITS;
  const kitOrders = kitOrdersAll.slice().sort((a, c) => {
    const ap = isPacked(a), cp = isPacked(c);
    if(ap !== cp) return ap ? 1 : -1;                                  // unpacked kits first
    return byDay(a, c);                                                // then soonest appointment
  }).slice(0, 200);
  const KC = LOOK_COL + 24, KL = off => colLetter(KC + off);
  const KMATCH = "$" + KL(8) + "$1";

  sheet.getRange("A" + k).setValue("Kits" + (kitOrders.length ? "  —  " + toPack.length + " to pack  ·  " + unshipped + " not shipped" : ""))
       .setFontFamily("Cormorant Garamond").setFontSize(18).setFontWeight("bold").setFontColor(COLORS.ink);
  sheet.setRowHeight(k, 34);
  sheet.getRange("A" + (k + 1)).setValue("Pick a kit order ▸").setFontSize(10).setFontWeight("bold").setFontColor(COLORS.muted).setVerticalAlignment("middle");
  sheet.setRowHeight(k + 1, 34);

  if(!kitOrders.length){
    sheet.getRange("B" + (k + 1) + ":I" + (k + 1)).merge().setValue("No pending or approved bookings have a care kit right now.")
         .setFontColor(COLORS.muted).setFontStyle("italic").setVerticalAlignment("middle");
  }else{
    const kitRows = kitOrders.map(b => [
      "#" + b.row + " · " + (b.name || "?") + " · " + kitLabel(b) + " · " + (asDate(b.date) || "no date") + " · " +
        (isPacked(b) ? "packed ✓" : "TO PACK") + (isShipped(b) ? " · shipped ✓" : ""),
      b.name || "—", kitLabel(b), whenOf(b), b.serviceLabel || "—", b.status
    ]);
    sheet.getRange(2, KC, kitRows.length, 6).setNumberFormat("@");
    sheet.getRange(2, KC, kitRows.length, 6).setValues(kitRows);
    const prevKitRow = (prevKit.match(/^#(\d+)/) || [])[1];
    const keptKit = prevKitRow ? kitRows.map(r => r[0]).filter(l => l.indexOf("#" + prevKitRow + " ·") === 0)[0] : "";
    const pickedLabel = keptKit || kitRows[0][0];
    sheet.getRange("B" + (k + 1) + ":E" + (k + 1)).merge().setValue(pickedLabel)
         .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInRange(sheet.getRange(2, KC, kitRows.length, 1), true).setAllowInvalid(true).build())
         .setBackground(COLORS.blush).setFontColor(COLORS.pink).setFontWeight("bold").setFontSize(11)
         .setVerticalAlignment("middle").setHorizontalAlignment("left")
         .setBorder(true, true, true, true, false, false, COLORS.pink, SpreadsheetApp.BorderStyle.SOLID);
    sheet.getRange("F" + (k + 1) + ":I" + (k + 1)).merge().setValue("Kits still to pack come first · only pending/approved bookings that have a kit are listed")
         .setFontSize(9).setFontColor(COLORS.muted).setFontStyle("italic").setVerticalAlignment("middle").setWrap(true);

    const kref = off => "$" + KL(off) + "$2:$" + KL(off) + "$" + (kitRows.length + 1);
    sheet.getRange(1, KC + 8).setFormula("=IFERROR(MATCH(" + absRef(DASH.KPICK) + "," + kref(0) + ",0),0)");
    const kpull = off => "=IF(" + KMATCH + "=0,\"—\",INDEX(" + kref(off) + "," + KMATCH + "))";
    const kfield = (r, lc, v1, v2, label, off) => {
      sheet.getRange(r, lc).setValue(label).setFontSize(9).setFontWeight("bold").setFontColor(COLORS.muted).setVerticalAlignment("middle").setBackground(WHITE);
      sheet.getRange(r, v1, 1, v2 - v1 + 1).merge().setFormula(kpull(off)).setFontSize(11).setFontColor(COLORS.ink)
           .setVerticalAlignment("middle").setHorizontalAlignment("left").setWrap(true).setBackground(WHITE);
    };
    kfield(k + 2, 1, 2, 3, "Client", 1);   kfield(k + 2, 4, 5, 6, "Kit", 2);
    kfield(k + 3, 1, 2, 3, "Service", 4);  kfield(k + 3, 4, 5, 6, "Appointment", 3);
    sheet.getRange("B" + (k + 2)).setFontWeight("bold");
    sheet.getRange("E" + (k + 2)).setFontWeight("bold").setFontColor(COLORS.pink);
    const pickedRow = Number((pickedLabel.match(/^#(\d+)/) || [])[1]);
    const pickedBooking = kitOrders.filter(b => b.row === pickedRow)[0];
    [[k + 2, "Packed?  ▸", DASH.KPACK, pickedBooking && isPacked(pickedBooking), "◂ tick when this kit is packed"],
     [k + 3, "Shipped?  ▸", DASH.KSHIP, pickedBooking && isShipped(pickedBooking), "◂ tick once it's shipped / handed over"]].forEach(c => {
      sheet.getRange(c[0], 7).setValue(c[1]).setFontSize(10).setFontWeight("bold").setFontColor(COLORS.pink)
           .setVerticalAlignment("middle").setHorizontalAlignment("right").setBackground(WHITE);
      sheet.getRange(c[2]).insertCheckboxes().setValue(!!c[3]).setHorizontalAlignment("center").setVerticalAlignment("middle").setBackground(COLORS.blush);
      sheet.getRange(c[0], 9).setValue(c[4] + " — saves to Bookings by itself").setFontSize(9)
           .setFontColor(COLORS.muted).setFontStyle("italic").setVerticalAlignment("middle").setBackground(WHITE);
    });
    sheet.setRowHeight(k + 2, 30); sheet.setRowHeight(k + 3, 30);
    sheet.getRange("A" + (k + 2) + ":I" + (k + 3)).setBorder(true, true, true, true, false, false, COLORS.pink, SpreadsheetApp.BorderStyle.SOLID);
  }
  sheet.setRowHeight(k + 4, 14);

  // ---------- REVENUE & CHARTS: one tick shows the numbers and the whole chart panel; unticking collapses it ----------
  const v = ROW.REV;
  const allTime = approvedAll.reduce((s, b) => s + numeric(b), 0);
  const thisMonth = approvedAll.filter(b => { const d = parseDay(b); return d && d.getMonth() === today.getMonth() && d.getFullYear() === today.getFullYear(); })
                               .reduce((s, b) => s + numeric(b), 0);
  const extras = approvedAll.filter(hasReceived).reduce((sum, b) => sum + Math.max(0, Number(b.amountPaid) - (isNaN(Number(b.total)) ? 0 : Number(b.total))), 0);
  sheet.getRange("A" + v).setValue("Revenue & charts  ▸").setFontFamily("Cormorant Garamond").setFontSize(15).setFontWeight("bold").setFontColor(COLORS.ink).setVerticalAlignment("middle");
  sheet.getRange(DASH.REV).insertCheckboxes().setValue(showRevenue)
       .setBackground(COLORS.blush).setHorizontalAlignment("center").setVerticalAlignment("middle")
       .setBorder(true, true, true, true, false, false, COLORS.pink, SpreadsheetApp.BorderStyle.SOLID);
  sheet.getRange("C" + v + ":" + LAST + v).merge()
       .setValue(showRevenue
         ? "All-time approved: $" + allTime.toLocaleString("en-US") + "     ·     This month: $" + thisMonth.toLocaleString("en-US") +
           "     ·     Of which extra / tips: $" + extras.toLocaleString("en-US") + "        (untick the box to hide)"
         : "Hidden — tick the box to show your revenue and charts")
       .setFontColor(showRevenue ? COLORS.ink : COLORS.muted).setFontWeight(showRevenue ? "bold" : "normal").setFontSize(11).setVerticalAlignment("middle");
  sheet.setRowHeight(v, 38);

  const CHART_DATA_COL = 20;                             // column T onward — hidden helper cells, clear of A–I
  const chartBlock = (offset, rows) => {
    const range = sheet.getRange(1, CHART_DATA_COL + offset * 3, rows.length, 2);
    range.setValues(rows);
    return range;
  };
  let chartX = 0;
  const nextX = width => { const x = chartX; chartX += width + 12; return x; };
  // The bordered backgroundColor gives every chart its own clean "panel" card look.
  const pieChart = (range, title, colors) =>
    sheet.newChart().setChartType(Charts.ChartType.PIE)
      .addRange(range)
      .setPosition(v + 1, 1, nextX(270), 0)
      .setOption("title", title).setOption("titleTextStyle", { fontSize: 11, bold: true })
      .setOption("pieHole", 0.4).setOption("colors", colors)
      .setOption("legend", { position: "bottom", textStyle: { fontSize: 9 } })
      .setOption("backgroundColor", { fill: WHITE, stroke: COLORS.pink, strokeWidth: 1 })
      .setOption("width", 270).setOption("height", 210)
      .build();

  if(showRevenue){
    const revRange = chartBlock(0, [["Week", "Revenue"]].concat(weeks.map(w => [w.label, w.sum])));
    sheet.insertChart(sheet.newChart().setChartType(Charts.ChartType.COLUMN)
      .addRange(revRange)
      .setPosition(v + 1, 1, nextX(420), 0)
      .setOption("title", "Revenue by week").setOption("titleTextStyle", { fontSize: 11, bold: true })
      .setOption("legend", "none").setOption("colors", [COLORS.pink])
      .setOption("hAxis", { textStyle: { fontSize: 8 }, slantedText: true, slantedTextAngle: 30 })
      .setOption("backgroundColor", { fill: WHITE, stroke: COLORS.pink, strokeWidth: 1 })
      .setOption("width", 420).setOption("height", 210)
      .build());
    const collectedAmt = approvedAll.filter(isPaid).length * dep;
    const awaitingAmt = awaiting.length * dep;
    if(collectedAmt + awaitingAmt > 0)
      sheet.insertChart(pieChart(chartBlock(1, [["Status", "Amount"], ["Collected", collectedAmt], ["Awaiting", awaitingAmt]]),
        "Deposits: collected vs. awaiting", [COLORS.pink, COLORS.grey]));

    const serviceCounts = {};
    all.filter(isActive).forEach(b => {
      const label = isBundle(b) ? "Bundle" : String(b.serviceLabel || "Other").split(" — ")[0].trim() || "Other";
      serviceCounts[label] = (serviceCounts[label] || 0) + 1;
    });
    const serviceRows = Object.keys(serviceCounts).map(key => [key, serviceCounts[key]]);
    if(serviceRows.length)
      sheet.insertChart(pieChart(chartBlock(2, [["Service", "Count"]].concat(serviceRows)), "Service popularity",
        [COLORS.pink, COLORS.gold, COLORS.green, COLORS.grey, COLORS.blush]));

    const clientTypeCounts = { "Awaiting first visit": 0, "New client": 0, "Returning": 0, "Regular": 0 };
    clients.forEach(c => { if(clientTypeCounts[c.type] !== undefined) clientTypeCounts[c.type]++; });
    const clientRows = Object.keys(clientTypeCounts).filter(key => clientTypeCounts[key] > 0).map(key => [key, clientTypeCounts[key]]);
    if(clientRows.length)
      sheet.insertChart(pieChart(chartBlock(3, [["Type", "Count"]].concat(clientRows)), "Client breakdown",
        [COLORS.grey, COLORS.blush, COLORS.green, COLORS.gold]));

    const kitCounts = { "Mini": 0, "Luxury": 0, "None": 0 };
    all.filter(isActive).forEach(b => { const t = kitTier(b); kitCounts[t === "—" ? "None" : t]++; });
    const kitChartRows = Object.keys(kitCounts).filter(key => kitCounts[key] > 0).map(key => [key, kitCounts[key]]);
    if(kitChartRows.length)
      sheet.insertChart(pieChart(chartBlock(4, [["Kit", "Count"]].concat(kitChartRows)), "Kit usage", [COLORS.grey, COLORS.blush, COLORS.gold]));
  }else{
    sheet.hideRows(v + 1, CHART_ROWS);
  }
  sheet.setRowHeight(v + CHART_ROWS + 1, 14);

  // ---------- settings (bottom): the pink boxes save themselves ----------
  const s = ROW.SET;
  sheet.getRange("A" + s).setValue("Settings").setFontFamily("Cormorant Garamond").setFontSize(13)
       .setFontWeight("bold").setFontColor(COLORS.ink).setVerticalAlignment("middle");
  const settingBox = (a1, val, fmt) => sheet.getRange(a1).setValue(val).setNumberFormat(fmt)
       .setBackground(COLORS.blush).setFontColor(COLORS.pink).setFontWeight("bold").setHorizontalAlignment("center").setVerticalAlignment("middle");
  const settingLabel = (a1, text) => sheet.getRange(a1).setValue(text).setFontSize(9).setFontColor(COLORS.muted)
       .setHorizontalAlignment("right").setVerticalAlignment("middle");
  settingLabel("B" + s, "Deposit $");              settingBox("C" + s, settings.depositAmount, "$#,##0");
  settingLabel("D" + s, "Reply promise (hrs)");    settingBox("E" + s, settings.responseHours, "0");
  settingLabel("F" + s, "Min gap (min)");          settingBox("G" + s, settings.minGapMinutes, "0");
  sheet.getRange("H" + s + ":I" + s).merge().setValue("Edit a pink box — it saves automatically, no code needed.")
       .setFontSize(9).setFontColor(COLORS.muted).setFontStyle("italic").setVerticalAlignment("middle");
  sheet.setRowHeight(s, 30);

  sheet.setConditionalFormatRules(cfRules);
  sheet.hideColumns(CHART_DATA_COL, HIDE_TO - CHART_DATA_COL + 1);   // chart helper cells + the hidden lookup tables
  sheet.setTabColor(COLORS.pink);
}

// "Denied & Rescheduled": every booking that didn't go ahead as booked, newest first, with what
// (if anything) still has to happen to the deposit. Their days are open again on the website.
function writeMovedSheet(all){
  const sheet = getOrCreateSheet("Denied & Rescheduled");
  const dep = getSettings().depositAmount;
  const f = sheet.getFilter(); if(f) f.remove();
  sheet.setFrozenRows(0); sheet.setFrozenColumns(0);
  const everything = sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns());
  everything.breakApart();
  sheet.clear();
  everything.clearDataValidations();                    // clear() leaves old checkboxes behind
  sheet.setHiddenGridlines(true);
  if(sheet.getMaxColumns() < 12) sheet.insertColumnsAfter(sheet.getMaxColumns(), 12 - sheet.getMaxColumns());

  const headers = ["Status", "Client", "Phone", "Hairstyle / service", "Original date & time", "Deposit", "Total", "What to do", "Notes", "Refund sent?", "Bring back?"];
  const W = headers.length, TEXT_W = 9, HEAD = 3, ID_COL = 12;

  sheet.getRange(1, 1, 1, W).merge().setValue("Denied & Rescheduled").setBackground(COLORS.ink).setFontColor(COLORS.cream)
       .setFontFamily("Cormorant Garamond").setFontSize(24).setFontWeight("bold").setVerticalAlignment("middle");
  sheet.getRange(2, 1, 1, W).merge()
       .setValue("Denied, rescheduled and cancelled bookings live here (they're tucked out of the Bookings tab). Their date is open again on the website. " +
                 "Tick \"Refund sent?\" once you've sent a deposit back, or \"Bring back?\" if you changed your mind — it returns to Bookings as pending.")
       .setBackground(COLORS.cream).setFontColor(COLORS.muted).setFontSize(9).setWrap(true).setVerticalAlignment("middle");
  sheet.setRowHeight(1, 46); sheet.setRowHeight(2, 38);

  sheet.getRange(HEAD, 1, 1, W).setValues([headers]);
  styleHeaderRow(sheet.getRange(HEAD, 1, 1, W));
  sheet.setRowHeight(HEAD, 32);
  sheet.setFrozenRows(HEAD);

  const rows = all.filter(isMoved).sort(byNewest);
  if(rows.length){
    const n = rows.length, first = HEAD + 1;
    sheet.getRange(first, 1, n, TEXT_W).setNumberFormat("@");
    sheet.getRange(first, 7, n, 1).setNumberFormat("$#,##0");
    sheet.getRange(first, 1, n, TEXT_W).setValues(rows.map(b => {
      let todo;
      if(b.status === "rescheduled") todo = isPaid(b) ? "Book their new date — the $" + depositFor_(b) + " deposit carries over" : "Waiting for their new date";
      else if(isRefunded(b)) todo = "Done — deposit refunded ✓";
      else if(isPaid(b)) todo = "Send back $" + depositFor_(b) + ", then tick \"Refund sent?\" →";
      else todo = "Nothing owed — no deposit was taken";
      return [b.status, b.name, fmtPhone(b.phone), b.serviceLabel, whenOf(b), depositText(b, dep), money(b), todo, b.notes || "—"];
    }));
    sheet.getRange(first, ID_COL, n, 1).setNumberFormat("@");
    sheet.getRange(first, ID_COL, n, 1).setValues(rows.map(b => [String(b.id)]));        // hidden: which booking each row is
    sheet.getRange(first, 1, n, W).setFontSize(10).setVerticalAlignment("middle").setWrap(true)
         .setBackgrounds(rows.map((b, i) => new Array(W).fill(i % 2 ? COLORS.cream : "#FFFFFF")));
    sheet.getRange(first, 2, n, 1).setFontWeight("bold");
    sheet.getRange(first, 7, n, 1).setHorizontalAlignment("right");
    sheet.getRange(first, 10, n, 2).setHorizontalAlignment("center");
    sheet.getRange(first, 11, n, 1).insertCheckboxes().setValue(false);
    rows.forEach((b, i) => {
      const st = STATUS_STYLE[b.status];
      sheet.getRange(first + i, 1).setBackground(st[0]).setFontColor(st[1]).setFontWeight("bold");
      const refundable = isPaid(b) && b.status !== "rescheduled";                        // a rescheduled deposit carries over, so nothing to refund
      if(refundable) sheet.getRange(first + i, 10).insertCheckboxes().setValue(isRefunded(b));
      if(refundable && !isRefunded(b)) sheet.getRange(first + i, 8).setBackground(COLORS.alertBg).setFontColor(COLORS.alertText).setFontWeight("bold");
    });
    sheet.getRange(HEAD, 1, n + 1, W).createFilter();
  }else{
    sheet.getRange(HEAD + 1, 1).setValue("Nothing denied or rescheduled — every booking is going ahead.").setFontColor(COLORS.muted).setFontStyle("italic");
  }
  [110, 150, 115, 210, 170, 200, 70, 290, 220, 95, 95].forEach((w, i) => sheet.setColumnWidth(i + 1, w));
  sheet.hideColumns(ID_COL);
  sheet.setTabColor("#2C4560");
}


/* ================================================================
   8. ONE-TIME SETUP / TIDY-UP  (safe to run any time)
   ================================================================ */

function formatSheet(){
  const repaired = repairLegacyRows();        // 1. rescue rows the old script wrote to the wrong columns
  const compacted = compactBookingsSheet();   // 2. pull any rows stranded at row 1000+ back to the top
  if(REORDER_COLUMNS) reorderBookingColumns();// 3. most-used columns first
  formatBookingsSheet();                      // 4. compact, modern look
  cleanLegacyValues();                        // 5. readable phones, dates, times
  refreshViews();                             // 6. Dashboard + Clients
  let emailNote = "";
  try{ ensureEditTrigger(); }catch(err){ emailNote = " (Approval emails from the Status dropdown could NOT be turned on: " + err.message + ")"; }   // 7. lets the dropdown send email
  try{ ensureBackupTrigger(); }catch(err){}                    // 8. weekly Drive backup
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ["Dashboard", "Client Updates", "Hair Orders", "Clients", "Kits", "Denied & Rescheduled", "Bookings"].forEach((name, i) => {
    const s = ss.getSheetByName(name);
    if(s){ ss.setActiveSheet(s); ss.moveActiveSheet(i + 1); }
  });
  ss.setActiveSheet(ss.getSheetByName("Dashboard"));
  const notes = [];
  if(repaired) notes.push("repaired " + repaired + " booking row(s)");
  if(compacted) notes.push("moved " + compacted + " row(s) back up from further down the sheet");
  ss.toast((notes.length ? "Done — " + notes.join(" and ") + " too." : "Done — everything is tidy.") + emailNote, "Ehiffect", 8);
}

// Before the script found columns by header name, it wrote every booking to fixed positions.
// Once a column was inserted in your sheet, those rows landed one column off (the status ended
// up under "pricing", the timestamp under "status"). This moves each such row's values back
// under their correct headers. Healthy rows are never touched, and it's safe to re-run.
function repairLegacyRows(){
  const sheet = getSheet();
  const cols = getColumns(sheet);
  const data = sheet.getDataRange().getValues();
  const OLD_POSITIONS = HEADERS.slice(0, 20);         // the fixed order the old script wrote
  let fixed = 0;
  for(let i = 1; i < data.length; i++){
    const row = data[i];
    if(VALID_STATUSES.indexOf(String(row[cols.map.total]).trim()) === -1) continue;   // healthy: a real total is not a status word
    const out = new Array(cols.width).fill("");
    OLD_POSITIONS.forEach((field, p) => { out[cols.map[field]] = (row[p] === undefined ? "" : row[p]); });
    // If an approval was typed over the timestamp, keep the approval and clear the timestamp.
    const overwritten = String(out[cols.map.submittedAt]).trim();
    if(VALID_STATUSES.indexOf(overwritten) !== -1){
      out[cols.map.status] = overwritten;
      out[cols.map.submittedAt] = "";
    }
    sheet.getRange(i + 1, 1, 1, cols.width).setValues([out]);
    fixed++;
  }
  return fixed;
}

// formatBookingsSheet formats 1000 rows ahead so new bookings inherit the styling — but that
// makes Sheets treat those blank rows as "used", so bookings can end up stranded way down at
// row 1000, 1002, etc. instead of near the top with the rest of your data. This pulls every
// real booking back up so they sit right under the header with no gaps. Safe to re-run.
function compactBookingsSheet(){
  const sheet = getSheet();
  const cols = getColumns(sheet);
  const lastRow = sheet.getLastRow();
  if(lastRow < 2) return 0;
  const data = sheet.getRange(2, 1, lastRow - 1, cols.width).getValues();
  const kept = data.filter(r => r[cols.map.id] || r[cols.map.name] || r[cols.map.phone]);
  if(kept.length === data.length) return 0;             // already contiguous, nothing to do
  sheet.getRange(2, 1, data.length, cols.width).clearContent();
  if(kept.length) sheet.getRange(2, 1, kept.length, cols.width).setValues(kept);
  return kept.length;
}

// Puts the columns you actually use on the left; technical ones go to the right.
function reorderBookingColumns(){
  const sheet = getSheet();
  const width = getColumns(sheet).width;
  sheet.setFrozenColumns(0);
  const filter = sheet.getFilter(); if(filter) filter.remove();
  const everything = sheet.getRange(1, 1, 1, width);
  for(let n = 0; n < 5; n++){ try{ everything.shiftColumnGroupDepth(-1); }catch(e){ break; } }  // clear old groups
  sheet.showColumns(1, width);
  DISPLAY_ORDER.forEach((field, i) => {
    const from = getColumns(sheet).map[field];
    if(from !== i) sheet.moveColumns(sheet.getRange(1, from + 1), i + 1);
  });
}

function formatBookingsSheet(){
  const sheet = getSheet();
  const cols = getColumns(sheet);
  const c = cols.map;
  const ROWS = 300;                                    // formats ahead so new rows inherit it (kept modest — a
                                                        // bigger number formats/conditional-formats more blank
                                                        // rows than you need, which is what makes Sheets feel laggy)

  // A new sheet only has 1000 rows; make room so formatting 1000 rows ahead can't run off the end.
  if(sheet.getMaxRows() < ROWS + 1) sheet.insertRowsAfter(sheet.getMaxRows(), ROWS + 1 - sheet.getMaxRows());
  if(sheet.getMaxColumns() < cols.width) sheet.insertColumnsAfter(sheet.getMaxColumns(), cols.width - sheet.getMaxColumns());

  sheet.setHiddenGridlines(true);
  sheet.setTabColor(COLORS.ink);
  styleHeaderRow(sheet.getRange(1, 1, 1, cols.width));
  sheet.setRowHeight(1, 34);
  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(c.name + 1);                  // keeps the client name visible when scrolling

  // compact widths
  const widths = {
    name: 125, phone: 110, ig: 100, email: 170, date: 85, time: 80, status: 95, depositPaid: 70, depositRefunded: 90,
    serviceLabel: 200, total: 65, amountPaid: 85, grandTotal: 85, lastEmail: 220, dealsUsed: 150, giftKit: 170, careKitCost: 150, kitComp: 85, kitPacked: 85, shipped: 75, serviced: 75, servicedOn: 95, dealAlert: 200,
    checks: 240, notes: 180, submittedAt: 135, photoUrls: 100, bookingType: 95, partnerName: 115, partnerContact: 125
  };
  Object.keys(widths).forEach(f => sheet.setColumnWidth(c[f] + 1, widths[f]));

  // technical columns stay out of sight (their info lives on the Clients tab)
  ["id", "visitCount", "loyaltyFlag", "dealKeys", "approvalEmailed", "calendarEvent", "emailLog", "rebookEmailed", "manageToken", "checkIn", "thread",
   "reqWithin24", "threadNeedsReply", "depositEmailed", "statusEmailed", "reviewAsked"].forEach(f => { if(c[f] !== undefined) sheet.hideColumns(c[f] + 1); });

  // Partner details fold into a group you can open with the small [+] above the headers.
  if(c.partnerContact - c.bookingType === 2){
    const first = c.bookingType + 1;
    if(sheet.getColumnGroupDepth(first) === 0) sheet.getRange(1, first, 1, 3).shiftColumnGroupDepth(1);
    sheet.getColumnGroup(first, 1).collapse();
  }

  const data = sheet.getRange(2, 1, ROWS, cols.width);
  data.setFontSize(10).setVerticalAlignment("middle");
  ["serviceLabel", "dealsUsed", "dealAlert", "checks", "notes", "giftKit", "careKitCost"].forEach(f =>
    sheet.getRange(2, c[f] + 1, ROWS, 1).setWrap(true));
  ["photoUrls", "dealKeys"].forEach(f =>                // long links get clipped so rows stay short
    sheet.getRange(2, c[f] + 1, ROWS, 1).setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP));

  // Plain text for phone/date/time/submittedAt so Sheets can't reinterpret them; tidy price format.
  ["phone", "date", "time", "submittedAt", "servicedOn"].forEach(f =>
    sheet.getRange(2, c[f] + 1, ROWS, 1).setNumberFormat("@"));
  sheet.getRange(2, c.total + 1, ROWS, 1).setNumberFormat("$#,##0");
  sheet.getRange(2, c.amountPaid + 1, ROWS, 1).setNumberFormat("$#,##0.00");
  sheet.getRange(2, c.grandTotal + 1, ROWS, 1).setNumberFormat("$#,##0.00");

  // soft alternating row colors
  sheet.getBandings().forEach(b => b.remove());
  sheet.getRange(2, 1, ROWS, cols.width).applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY, false, false)
       .setFirstRowColor("#FFFFFF").setSecondRowColor(COLORS.cream);

  // filter buttons on the header row
  const filter = sheet.getFilter(); if(filter) filter.remove();
  sheet.getRange(1, 1, Math.max(sheet.getLastRow(), 2), cols.width).createFilter();

  // checkboxes: deposit received, deposit sent back, "this kit was free", and "kit packed"
  [c.depositPaid, c.depositRefunded, c.kitComp, c.kitPacked, c.shipped, c.serviced].forEach(ci =>
    sheet.getRange(2, ci + 1, ROWS, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build())
         .setHorizontalAlignment("center"));

  // status dropdown + colors, alert highlights
  const statusRange = sheet.getRange(2, c.status + 1, ROWS, 1);
  statusRange.setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(VALID_STATUSES, true).setAllowInvalid(false).build());

  const rules = [
    { text: "approved",  bg: "#C9E3C6", fg: "#2F5C2B" },
    { text: "denied",    bg: "#E9C9C9", fg: "#7A2F2F" },
    { text: "no-show",   bg: "#D6C9F0", fg: "#4A3670" },
    { text: "pending",   bg: "#F5E3B3", fg: "#7A5C14" },
    { text: "rescheduled", bg: "#D3E3F4", fg: "#2F4C6E" },
    { text: "cancelled", bg: COLORS.grey, fg: COLORS.muted }
  ].map(r => SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(r.text)
      .setBackground(r.bg).setFontColor(r.fg).setBold(true).setRanges([statusRange]).build());

  const alertRange = sheet.getRange(2, c.dealAlert + 1, ROWS, 1);
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied("=LEN($" + colLetter(c.dealAlert + 1) + "2)>0")
    .setBackground(COLORS.alertBg).setFontColor(COLORS.alertText).setBold(true).setRanges([alertRange]).build());

  // scheduling / partner / no-show warnings (only lines containing ⚠ turn red)
  const checksRange = sheet.getRange(2, c.checks + 1, ROWS, 1);
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=ISNUMBER(SEARCH("⚠",$' + colLetter(c.checks + 1) + '2))')
    .setBackground(COLORS.alertBg).setFontColor(COLORS.alertText).setBold(true).setRanges([checksRange]).build());

  // luxury kits stand out so you know which ones to pack
  [c.giftKit, c.careKitCost].forEach(ci => rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextContains("Luxury").setBackground(COLORS.gold).setFontColor("#7A5C14").setBold(true)
    .setRanges([sheet.getRange(2, ci + 1, ROWS, 1)]).build()));

  // complimentary kit ticked → gold badge; deposit refunded ticked → green badge
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied("=$" + colLetter(c.kitComp + 1) + "2=TRUE")
    .setBackground(COLORS.gold).setFontColor("#7A5C14").setBold(true)
    .setRanges([sheet.getRange(2, c.kitComp + 1, ROWS, 1)]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied("=$" + colLetter(c.depositRefunded + 1) + "2=TRUE")
    .setBackground(COLORS.green).setFontColor("#2F5C2B").setBold(true)
    .setRanges([sheet.getRange(2, c.depositRefunded + 1, ROWS, 1)]).build());
  [c.kitPacked, c.shipped, c.serviced].forEach(ci => rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied("=$" + colLetter(ci + 1) + "2=TRUE")
    .setBackground(COLORS.green).setFontColor("#2F5C2B").setBold(true)
    .setRanges([sheet.getRange(2, ci + 1, ROWS, 1)]).build()));

  sheet.setConditionalFormatRules(rules);
  SpreadsheetApp.flush();
}

// Rewrites old values into readable text: phone 260-298-2022, dates 09/23/2026, times 2:30 PM,
// and timestamps like 1789652770960 -> 09/19/2026 09:26 AM. Only cells that need it are changed.
function cleanLegacyValues(){
  const sheet = getSheet();
  const c = getColumns(sheet).map;
  const n = sheet.getLastRow() - 1;
  if(n < 1) return;
  const fixers = { phone: fmtPhone, submittedAt: asText, date: asDate, time: asTime };
  Object.keys(fixers).forEach(field => {
    const range = sheet.getRange(2, c[field] + 1, n, 1);
    const before = range.getValues();
    const after = before.map(r => [r[0] === "" ? "" : fixers[field](r[0])]);
    if(after.some((r, i) => String(r[0]) !== String(before[i][0]))){
      range.setNumberFormat("@");
      range.setValues(after);
    }
  });
}

function testEmail(){
  sendMail_({ to: OWNER_EMAIL, subject: "Test email from Ehiffect script", body: "If you're reading this, email sending works!" });
}
