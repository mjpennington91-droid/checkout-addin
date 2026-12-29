/* checkOut for Outlook: task pane.
   Three ways in:
   - Reading an email ("Send checkOut link"): reads only that email (sender, date it arrived, text), suggests the apartment
     and what kind of email it is, and opens a reply with the checklist link for staff to check and send.
   - Writing a new email ("Add checkOut link"): staff type the resident's email, name and apartment and the date notice
     was provided; the add-in fills in this email's recipient, subject and text.
   - Pinned with no email selected: the same form, which opens a new email instead.
   Nothing is ever sent by the add-in. Outside Outlook (no Office connection) it runs as a demo with an example email.
   No backend yet: links are not signed and notices are not recorded anywhere except in the email itself. */
(function () {
"use strict";

var DEMO = false, item = null, mode = "loading", view = "main";
var app = document.getElementById("app"), foot = document.getElementById("foot");
var settings = { building: "", signoff: "", checklistUrl: "" };
var residents = {};          // remembered: email -> { n: name, u: apartment, s: "YYYY-MM-DD" last used }
var MAX_REMEMBERED = 200;    // keeps add-in settings well under Outlook's 32 KB limit
var R = {};                  // the current resident and email being worked on
var done = null;             // what was just drafted, for the confirmation card

/* ---------- Small helpers ---------- */
function h(tag, attrs) {
  var el = document.createElement(tag);
  for (var k in attrs || {}) {
    var v = attrs[k];
    if (v == null || v === false) continue;
    if (k === "text") el.textContent = v;
    else if (k.slice(0, 2) === "on") el.addEventListener(k.slice(2), v);
    else if (k === "value") el.value = v;
    else el.setAttribute(k, v === true ? "" : v);
  }
  (function add(list) { for (var i = 0; i < list.length; i++) { var c = list[i]; if (c == null || c === false) continue; if (Array.isArray(c)) add(c); else el.appendChild(typeof c === "string" ? document.createTextNode(c) : c); } })([].slice.call(arguments, 2));
  return el;
}
function esc(s) { return String(s == null ? "" : s).replace(/[&<>"']/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]; }); }
function pad(n) { return String(n).padStart(2, "0"); }
function toYMD(d) { return d.getFullYear() + "-" + pad(d.getMonth() + 1) + "-" + pad(d.getDate()); }
function parseYMD(s) { var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s || ""); return m ? new Date(+m[1], +m[2] - 1, +m[3]) : null; }
function fmtDate(d) { return d.toLocaleDateString("en-GB", { month: "long", day: "numeric", year: "numeric" }); }
function validEmail(v) { return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(v || "").trim()); }
function firstName(n) { return (String(n || "").trim().split(/\s+/)[0]) || "there"; }
function newRef() { var a = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789", s = ""; var r = new Uint32Array(6); (window.crypto || window.msCrypto).getRandomValues(r); for (var i = 0; i < 6; i++) s += a[r[i] % a.length]; return "MO-" + s; }
function slug(s) { return String(s || "").toLowerCase().replace(/[^a-z0-9]+/g, "-").replace(/^-|-$/g, "").slice(0, 40); }
/* Names in "Last, First" order, or with titles, read better turned round */
function cleanName(n) {
  n = String(n || "").replace(/["']/g, "").trim();
  var m = /^([^,]+),\s*(.+)$/.exec(n); if (m) n = m[2] + " " + m[1];
  if (/@/.test(n)) return "";
  return n;
}

/* ---------- Reading the email ---------- */
/* Apartment: "Apartment 4B", "Apt. 12", "Unit 3C", "#14B" */
function findUnit(text) {
  var m = /\b(?:apartment|apt\.?|flat|unit|suite|ste\.?)\s*(?:no\.?|number|#)?\s*([A-Z]?\d{1,4}\s?[A-Z]?)\b/i.exec(text) || /(?:^|\s)#\s?([A-Z]?\d{1,4}[A-Z]?)\b/i.exec(text);
  return m ? m[1].replace(/\s+/g, "").toUpperCase() : "";
}
/* What kind of email: a notice to move out, a question about leaving, or something else. Staff can change it. */
function findKind(text) {
  var t = text.toLowerCase();
  if (/how much notice|what notice|thinking (about|of) (leaving|moving)|considering (leaving|moving)|if i (wanted|want|were) to (leave|move)|what (happens|would happen) if i|weighing (things|it|up)|might (be )?(leave|leaving|move|moving)/.test(t)) return "question";
  if (/moving out|move out|move-out|moving away|giving (you )?(my )?notice|notice (to|that) (vacate|leave|move|i)|my notice|vacat(e|ing)|leaving (the|my) (apartment|unit|place)|terminat(e|ing) my|end(ing)? my (lease|tenancy|tenancy agreement)|not (be )?renew|won.t be renewing|last day/.test(t)) return "notice";
  return "other";
}
/* The move-out date the resident gives: "the end of January", "January 31", "Jan 31st, 2027", "31 January",
   "end of the month", "end of next month", and numeric dates in UK order ("31/1", "15.03.27"). Returns { ymd, text } for the next such date after the email arrived, or null.
   Staff can change it; it's passed in the link so the checklist starts with it filled in. */
var MONTHS = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"];
var MONTH_RE = "(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sept?(?:ember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\\.?";
function findMoveOut(text, sent) {
  var t = " " + String(text || "").toLowerCase().replace(/\s+/g, " ") + " ", base = new Date(sent.getFullYear(), sent.getMonth(), sent.getDate()), m, d = null;
  function mon(s) { return MONTHS.indexOf(s.slice(0, 3)); }
  function next(month, day, year) {   // the first such date on or after the email, unless a year is given
    var y = year ? (+year < 100 ? 2000 + +year : +year) : base.getFullYear();
    var x = day === "end" ? new Date(y, month + 1, 0) : new Date(y, month, day);
    if (!year && x < base) x = day === "end" ? new Date(y + 1, month + 1, 0) : new Date(y + 1, month, day);
    return x.getMonth() === ((month % 12) + 12) % 12 ? x : null;
  }
  if ((m = new RegExp("end of (?:the )?(this|next) month|end of the month").exec(t))) {
    d = new Date(base.getFullYear(), base.getMonth() + (m[1] === "next" ? 2 : 1), 0);
  } else if ((m = new RegExp("(?:end|last day) of " + MONTH_RE).exec(t))) {
    d = next(mon(m[1]), "end");
  } else if ((m = new RegExp("\\b" + MONTH_RE + " (\\d{1,2})(?:st|nd|rd|th)?\\b(?:,? (\\d{4}))?").exec(t)) && +m[2] >= 1 && +m[2] <= 31) {
    d = next(mon(m[1]), +m[2], m[3]);
  } else if ((m = new RegExp("\\b(\\d{1,2})(?:st|nd|rd|th)? (?:of )?" + MONTH_RE + "(?:,? (\\d{4}))?").exec(t)) && +m[1] >= 1 && +m[1] <= 31) {
    d = next(mon(m[2]), +m[1], m[3]);
  } else if ((m = /\b(\d{1,2})\/(\d{1,2})(?:\/(\d{2}|\d{4}))?\b/.exec(t) || /\b(\d{1,2})\.(\d{1,2})\.(\d{2}|\d{4})\b/.exec(t)) && +m[1] >= 1 && +m[1] <= 31 && +m[2] >= 1 && +m[2] <= 12) {
    d = next(+m[2] - 1, +m[1], m[3]);   // UK order: day first, so 15/3 is 15 March
  }
  if (!d || d < base) return null;
  return { ymd: toYMD(d), text: m[0].trim() };
}

/* ---------- Settings and remembered residents (saved in the mailbox's add-in settings) ---------- */
function loadStore() {
  var s = null, r = null;
  try {
    if (DEMO) { s = JSON.parse(localStorage.getItem("checkout.settings") || "null"); r = JSON.parse(localStorage.getItem("checkout.residents") || "null"); }
    else { s = Office.context.roamingSettings.get("settings"); r = Office.context.roamingSettings.get("residents"); }
  } catch (e) {}
  if (s && typeof s === "object") { settings.building = String(s.building || ""); settings.signoff = String(s.signoff || ""); settings.checklistUrl = String(s.checklistUrl || ""); }
  if (r && typeof r === "object") residents = r;
}
function saveStore(cb) {
  if (DEMO) {
    try { localStorage.setItem("checkout.settings", JSON.stringify(settings)); localStorage.setItem("checkout.residents", JSON.stringify(residents)); } catch (e) {}
    if (cb) cb(true); return;
  }
  Office.context.roamingSettings.set("settings", settings);
  Office.context.roamingSettings.set("residents", residents);
  Office.context.roamingSettings.saveAsync(function (res) { if (cb) cb(res.status === Office.AsyncResultStatus.Succeeded); });
}
function remember(email, name, unit) {
  email = String(email || "").trim().toLowerCase(); if (!validEmail(email) || !name || !unit) return;
  residents[email] = { n: name.slice(0, 80), u: unit.slice(0, 12), s: toYMD(new Date()) };
  var keys = Object.keys(residents);
  if (keys.length > MAX_REMEMBERED) {
    keys.sort(function (a, b) { return residents[a].s < residents[b].s ? -1 : 1; });
    keys.slice(0, keys.length - MAX_REMEMBERED).forEach(function (k) { delete residents[k]; });
  }
}
function known(email) { return residents[String(email || "").trim().toLowerCase()] || null; }
function team() { return settings.signoff || (settings.building ? "The " + settings.building + " team" : "The leasing team"); }

/* ---------- The link and the email ---------- */
function hostBase() { return location.href.replace(/[?#].*$/, "").replace(/[^/]*$/, ""); }
function checklistLink(ref) {
  var demoForm = !settings.checklistUrl;
  var base = settings.checklistUrl || hostBase() + "checklist.html";
  var q = "ref=" + encodeURIComponent(ref) + "&b=" + encodeURIComponent(slug(settings.building)) + "&apt=" + encodeURIComponent(R.unit) + "&notice=" + encodeURIComponent(R.date) + (R.move ? "&move=" + encodeURIComponent(R.move) : "");
  return base + (base.indexOf("?") > -1 ? "&" : "?") + q + (demoForm ? "#link" : "");
}
function subjectLine() { return "Your move-out checklist for Apartment " + R.unit; }
/* The agreed wording (Nov 2026). The "recorded your notice" sentence is always included: the date is the one staff confirmed. */
function noticeEmailHtml(link) {
  var d = parseYMD(R.date), P = function (t) { return '<p style="margin:0 0 12px">' + esc(t) + "</p>"; };
  var button = '<p style="margin:4px 0 16px"><a href="' + esc(link) + '" style="display:inline-block;padding:10px 18px;border:1.5px solid #C9D8E8;border-radius:12px;background:#FFFFFF;text-decoration:none;font-family:\'Segoe UI\',Arial,sans-serif;font-size:18px;font-weight:800;letter-spacing:-0.3px;color:#1A8FE8">' +
    '<img src="' + esc(hostBase() + "assets/email-door.png") + '" width="14" height="23" alt="" style="vertical-align:middle;border:0;margin-right:8px">' +
    '<span style="color:#3D5A78;vertical-align:middle">check</span><span style="color:#1A8FE8;vertical-align:middle">Out</span></a></p>';
  return '<div style="font-family:\'Segoe UI\',Arial,sans-serif;font-size:14px;color:#0F2236">' +
    P("Hello " + firstName(R.name) + ",") +
    P("Thanks for letting us know you're moving out of Apartment " + R.unit + ". We've recorded your notice as received on " + fmtDate(d) + ".") +
    P("Please follow the link below to confirm your check-out details so we can coordinate your move-out inspection and key handover. This should only take one minute.") +
    button +
    '<p style="margin:0 0 12px;font-size:12px;color:#5A6B7D">If the button doesn\'t work, copy this address into your browser: ' + esc(link) + "</p>" +
    P("Thank you,") + P(team()) + "</div>";
}
/* A resident asking about leaving: offer a chat, no link */
function questionEmailHtml() {
  var P = function (t) { return '<p style="margin:0 0 12px">' + esc(t) + "</p>"; };
  return '<div style="font-family:\'Segoe UI\',Arial,sans-serif;font-size:14px;color:#0F2236">' +
    P("Hello " + firstName(R.name) + ",") +
    P("Thanks for asking. Your tenancy agreement sets how much notice you'd need to give, and we're happy to go through it with you.") +
    P("Before you decide, we'd like to hear whether anything would make staying work better for you, including your rent. Would you be open to a short chat with our property manager? Reply with a time that suits you.") +
    P(team()) + "</div>";
}

/* ---------- Outlook actions ---------- */
function draftReply(kind) {
  var ref = newRef(), link = kind === "notice" ? checklistLink(ref) : "";
  var html = kind === "notice" ? noticeEmailHtml(link) : questionEmailHtml();
  remember(R.email, R.name, R.unit); saveStore();
  done = { kind: kind, how: "reply", ref: ref, link: link, html: html };
  if (DEMO) { render(); return; }
  try { item.displayReplyForm({ htmlBody: html }); } catch (e) { done = null; showError("Outlook couldn't open the reply: " + (e && e.message || e)); return; }
  render();
}
function draftNew() {
  var ref = newRef(), link = checklistLink(ref), html = noticeEmailHtml(link);
  remember(R.email, R.name, R.unit); saveStore();
  done = { kind: "notice", how: mode === "compose" ? "insert" : "new", ref: ref, link: link, html: html };
  if (DEMO) { render(); return; }
  if (mode === "compose") {
    var fails = [];
    var steps = [
      function (next) { item.to.setAsync([{ displayName: R.name, emailAddress: R.email }], next); },
      function (next) { item.subject.setAsync(subjectLine(), next); },
      function (next) { item.body.prependAsync(html, { coercionType: Office.CoercionType.Html }, next); }   // keeps any signature below
    ];
    (function run(i) {
      if (i === steps.length) { if (fails.length) { done = null; showError("Outlook couldn't fill in the email (" + fails.join(", ") + ")."); } else render(); return; }
      steps[i](function (res) { if (res.status !== Office.AsyncResultStatus.Succeeded) fails.push(res.error && res.error.message || "error"); run(i + 1); });
    })(0);
    return;
  }
  try { Office.context.mailbox.displayNewMessageForm({ toRecipients: [R.email], subject: subjectLine(), htmlBody: html }); }
  catch (e) { done = null; showError("Outlook couldn't open a new email: " + (e && e.message || e)); return; }
  render();
}
function copyLink() {
  var ref = newRef(), link = checklistLink(ref);
  if (R.email) remember(R.email, R.name, R.unit); saveStore();
  done = { kind: "notice", how: "copy", ref: ref, link: link };
  var ok = false, ta = h("textarea", { style: "position:fixed;opacity:0" }); ta.value = link; document.body.appendChild(ta); ta.select();
  try { ok = document.execCommand("copy"); } catch (e) {}
  document.body.removeChild(ta);
  if (!ok && navigator.clipboard) navigator.clipboard.writeText(link).then(function () { done.copied = true; render(); }, function () { render(); });
  done.copied = ok; render();
}

/* ---------- Views ---------- */
var errorText = "";
function showError(t) { errorText = t; render(); }
function render() {
  app.innerHTML = "";
  if (errorText) app.appendChild(h("div", { class: "note warn", role: "alert" }, errorText, " ", h("button", { type: "button", class: "btn link", text: "Dismiss", onclick: function () { errorText = ""; render(); } })));
  if (view === "settings" || !settings.building) renderSettings();
  else if (done) renderDone();
  else if (mode === "read") renderRead();
  else if (mode === "compose" || mode === "none") renderNew();
  else app.appendChild(h("p", { class: "muted", text: "Loading…" }));
  foot.textContent = mode === "read" ? "Reads only this email. Nothing is sent until you press Send." :
    mode === "compose" ? "Fills in only this email. Nothing is sent until you press Send." : "Nothing is sent until you press Send.";
  if (DEMO) renderDemoBar();
}

function field(labelText, input, hint) { return h("label", {}, labelText, input, hint ? h("span", { class: "hint", text: hint }) : null); }

function renderRead() {
  var from = R.fromName || R.email;
  app.appendChild(h("div", { class: "card" },
    h("h2", { text: "This email" }),
    h("dl", { class: "kv" }, h("dt", { text: "From" }), h("dd", { text: from + (R.fromName ? " <" + R.email + ">" : "") }),
      h("dt", { text: "Subject" }), h("dd", { text: R.subject || "(no subject)" })),
    h("div", { class: "stack" }, h("span", { class: "small muted", text: "What is it?" }),
      h("div", { class: "chips", role: "group", "aria-label": "Kind of email" },
        [["notice", "Moving out"], ["question", "Asking about leaving"], ["other", "Something else"]].map(function (k) {
          return h("button", { type: "button", class: "chip", "aria-pressed": R.kind === k[0] ? "true" : "false", text: k[1], onclick: function () { R.kind = k[0]; render(); } });
        })))));

  if (R.reading) { app.appendChild(h("p", { class: "muted", text: "Reading the email…" })); return; }
  if (R.kind === "other") {
    app.appendChild(h("div", { class: "note", text: "This doesn't look like a move-out notice. If it is, choose \"Moving out\" above." }));
    return;
  }
  var card = h("div", { class: "card" }, h("h2", { text: "Resident" }));
  var name = h("input", { type: "text", id: "name", value: R.name, autocomplete: "off", oninput: function () { R.name = name.value; sync(); } });
  var unit = h("input", { type: "text", id: "unit", value: R.unit, autocomplete: "off", placeholder: "4B", oninput: function () { R.unit = unit.value.trim().toUpperCase(); sync(); } });
  card.appendChild(field("Name", name));
  if (R.kind === "notice") {
    var date = h("input", { type: "date", id: "date", value: R.date, max: toYMD(new Date()), oninput: function () { R.date = date.value; sync(); } });
    card.appendChild(field("Apartment", unit, R.unitFrom === "remembered" ? "From the last time you used checkOut for this resident." : R.unitFrom === "email" ? "Found in the email. Check it's right." : "Not found in the email. Type it in."));
    card.appendChild(field("Date notice was provided", date, "The day this email arrived. Notice counts from this date."));
    card.appendChild(moveField());
  }
  var go = h("button", { type: "button", class: "btn primary", id: "draftBtn", text: R.kind === "notice" ? "Draft reply with checkOut link" : "Draft reply offering a chat", onclick: function () { draftReply(R.kind); } });
  var copy = R.kind === "notice" ? h("button", { type: "button", class: "btn", text: "Copy link only", onclick: copyLink }) : null;
  card.appendChild(h("div", { class: "stack" }, go, copy));
  if (R.kind === "question") card.appendChild(h("p", { class: "small muted", text: "No checklist link: they haven't given notice yet. The reply offers a chat with the property manager." }));
  app.appendChild(card);
  function sync() {
    var ok = R.name.trim() && (R.kind !== "notice" || (R.unit && parseYMD(R.date)));
    go.disabled = !ok; if (copy) copy.disabled = !ok;
  }
  sync();
}

/* Optional: the move-out date they gave. Sent in the link so their checklist starts with it filled in. */
function moveField() {
  var today = new Date(), max = new Date(today.getFullYear() + 1, today.getMonth(), today.getDate());
  var move = h("input", { type: "date", id: "move", value: R.move || "", min: toYMD(today), max: toYMD(max), oninput: function () { R.move = parseYMD(move.value) ? move.value : ""; R.moveText = ""; } });
  return field("Proposed move-out date", move, R.moveText ? "From the email: \u201c" + R.moveText + "\u201d. Their checklist starts with this date; they can change it."
    : mode === "read" ? "Not found in the email. Leave it empty and they'll choose it in the checklist." : "If they told you a date. Their checklist starts with it; they can change it.");
}

function renderNew() {
  var card = h("div", { class: "card" },
    h("h1", { text: mode === "compose" ? "Add a checkOut link to this email" : "New checkOut link" }),
    h("p", { class: "small muted", text: "For notice given by text, letter or in person." }));
  var email = h("input", { type: "email", id: "email", value: R.email, autocomplete: "off", placeholder: "resident@example.com" });
  var name = h("input", { type: "text", id: "name", value: R.name, autocomplete: "off" });
  var unit = h("input", { type: "text", id: "unit", value: R.unit, autocomplete: "off", placeholder: "4B" });
  var date = h("input", { type: "date", id: "date", value: R.date, max: toYMD(new Date()) });
  var sugg = h("div", { class: "sugg" }), emailHint = h("span", { class: "hint" });
  card.append(h("label", {}, "Resident's email", email, emailHint), sugg, field("Name", name), field("Apartment", unit),
    field("Date notice was provided", date, "Notice counts from this date."), moveField());
  var go = h("button", { type: "button", class: "btn primary", id: "draftBtn", text: mode === "compose" ? "Add checkOut link to this email" : "Draft email with checkOut link", onclick: draftNew });
  var copy = h("button", { type: "button", class: "btn", text: "Copy link to send by text", onclick: copyLink });
  card.append(h("div", { class: "stack" }, go, copy), h("p", { class: "small muted", text: "No email address? Copy the link and paste it into your text message." }));
  app.appendChild(card);

  function fill(k, c) { R.email = k; R.name = c.n; R.unit = c.u; R.filled = k; R.edited = false; email.value = k; name.value = c.n; unit.value = c.u; refresh(); }
  function refresh() {
    var t = R.email.trim().toLowerCase(), k = known(t);
    if (k && R.filled !== t && !R.edited) { R.name = k.n; R.unit = k.u; R.filled = t; name.value = k.n; unit.value = k.u; }
    sugg.innerHTML = "";
    var matches = t.length >= 2 && !k ? Object.keys(residents).filter(function (e) { return (e + " " + residents[e].n + " " + residents[e].u).toLowerCase().indexOf(t) > -1; }).slice(0, 4) : [];
    matches.forEach(function (e) {
      sugg.appendChild(h("button", { type: "button", class: "pick", onclick: function () { fill(e, residents[e]); } },
        h("b", { text: e }), h("div", { class: "small muted", text: residents[e].n + ", Apartment " + residents[e].u })));
    });
    emailHint.textContent = k ? "Name and apartment filled in from last time. Change them if needed." :
      matches.length ? "Choose a match, or keep typing." : t && validEmail(t) ? "Not used with checkOut before. Type their name and apartment." : "";
    var base = R.name.trim() && R.unit && parseYMD(R.date);
    go.disabled = !(base && validEmail(R.email)); copy.disabled = !base;
  }
  email.addEventListener("input", function () {
    R.email = email.value;
    if (R.filled && R.filled !== R.email.trim().toLowerCase() && !R.edited) { R.name = ""; R.unit = ""; name.value = ""; unit.value = ""; R.filled = null; }
    refresh();
  });
  name.addEventListener("input", function () { R.name = name.value; R.edited = true; refresh(); });
  unit.addEventListener("input", function () { R.unit = unit.value.trim().toUpperCase(); R.edited = true; refresh(); });
  date.addEventListener("input", function () { R.date = date.value; refresh(); });
  refresh();
}

function renderDone() {
  var what = { reply: "Reply opened", "new": "New email opened", insert: "Email filled in", copy: done.copied === false ? "Link ready to copy" : "Link copied" }[done.how];
  var card = h("div", { class: "card" }, h("div", { class: "note ok", text: what + (done.how === "copy" ? "" : ". Check it and press Send.") }));
  if (done.kind === "notice") {
    card.appendChild(h("dl", { class: "kv" },
      h("dt", { text: "Resident" }), h("dd", { text: R.name + ", Apartment " + R.unit }),
      h("dt", { text: "Notice from" }), h("dd", { text: fmtDate(parseYMD(R.date)) }),
      R.move ? h("dt", { text: "Move-out" }) : null, R.move ? h("dd", { text: fmtDate(parseYMD(R.move)) + " (they can change it)" }) : null,
      h("dt", { text: "Reference" }), h("dd", { text: done.ref })));
    if (done.how === "copy") {
      var box = h("input", { type: "text", readonly: true, value: done.link, onfocus: function () { box.select(); } });
      card.appendChild(field(done.copied === false ? "Select the link and copy it" : "Paste it into your text message", box));
    }
  }
  if (DEMO && done.html) card.appendChild(h("div", { class: "stack" }, h("span", { class: "small muted", text: "Demo: the email Outlook would open" }), (function () { var p = h("div", { class: "preview" }); p.innerHTML = done.html; return p; })()));
  card.appendChild(h("button", { type: "button", class: "btn", text: mode === "read" ? "Back to this email" : "Start another", onclick: function () { done = null; if (mode !== "read") resetNew(); render(); } }));
  app.appendChild(card);
}

function renderSettings() {
  var first = !settings.building;
  var b = h("input", { type: "text", id: "building", value: settings.building, placeholder: "Maple Court" });
  var s = h("input", { type: "text", id: "signoff", value: settings.signoff, placeholder: "The Maple Court team" });
  var u = h("input", { type: "url", id: "checklistUrl", value: settings.checklistUrl, placeholder: "https://…" });
  var msg = h("p", { class: "small", role: "status" });
  var save = h("button", { type: "button", class: "btn primary", text: first ? "Save and start" : "Save", onclick: function () {
    var url = u.value.trim();
    if (url && !/^https:\/\//i.test(url)) { msg.textContent = "The checklist address must start with https://"; return; }
    settings.building = b.value.trim().slice(0, 60); settings.signoff = s.value.trim().slice(0, 80); settings.checklistUrl = url.slice(0, 300);
    if (!settings.building) { msg.textContent = "Add the building name."; return; }
    save.disabled = true;
    saveStore(function (ok) { save.disabled = false; if (!ok) { msg.textContent = "Couldn't save. Try again."; return; } view = "main"; render(); });
  } });
  var n = Object.keys(residents).length;
  app.appendChild(h("div", { class: "card" },
    h("h1", { text: first ? "Set up checkOut" : "Settings" }),
    first ? h("p", { class: "small muted", text: "Once per mailbox. These are saved with your mailbox's add-in settings." }) : null,
    field("Building name", b, "Used in the link and the sign-off."),
    field("Sign-off", s, "Leave empty for \"The " + (b.value || "Maple Court") + " team\"."),
    field("Checklist address", u, "Where residents fill in the checklist. Leave empty to use the demo checklist."),
    msg, h("div", { class: "stack" }, save, first ? null : h("button", { type: "button", class: "btn", text: "Cancel", onclick: function () { view = "main"; render(); } }))));
  if (!first) app.appendChild(h("div", { class: "card" }, h("h2", { text: "Remembered residents" }),
    h("p", { class: "small muted", text: n ? n + " resident" + (n === 1 ? "" : "s") + " remembered, so their name and apartment fill in next time." : "None yet." }),
    n ? h("button", { type: "button", class: "btn", text: "Forget all", onclick: function () { residents = {}; saveStore(function () { render(); }); } }) : null));
}

/* ---------- Loading the current email ---------- */
function resetNew() { R = { email: "", name: "", unit: "", date: toYMD(new Date()), move: "", moveText: "", filled: null, edited: false }; }
function loadItem() {
  done = null; errorText = "";
  item = DEMO ? demoItem() : Office.context.mailbox.item;
  if (!item) { mode = "none"; resetNew(); render(); return; }
  if (typeof item.subject !== "string") { mode = "compose"; resetNew(); render(); return; }   // compose: subject is an object with getAsync
  mode = "read";
  var from = item.from || item.sender || {}, created = item.dateTimeCreated instanceof Date ? item.dateTimeCreated : new Date();
  R = { email: String(from.emailAddress || "").toLowerCase(), fromName: from.displayName || "", subject: item.subject || "", date: toYMD(created), reading: true };
  var k = known(R.email);
  R.name = k ? k.n : cleanName(R.fromName);
  render();
  item.body.getAsync(window.Office && Office.CoercionType ? Office.CoercionType.Text : "text", function (res) {
    var text = res.status === "succeeded" || (window.Office && Office.AsyncResultStatus && res.status === Office.AsyncResultStatus.Succeeded) ? String(res.value || "").slice(0, 20000) : "";
    /* only the resident's own words: stop at the first quoted earlier message */
    text = text.split(/\n\s*(?:On .{5,80} wrote:|From: .+\n|-{2,}\s*Original Message)/i)[0];
    var all = R.subject + "\n" + text, found = findUnit(all);
    R.kind = findKind(all); R.reading = false;
    var mv = findMoveOut(text, created); R.move = mv ? mv.ymd : ""; R.moveText = mv ? mv.text : "";
    R.unit = k ? k.u : found; R.unitFrom = k ? "remembered" : found ? "email" : "";
    render();
  });
}

/* ---------- Demo outside Outlook ---------- */
var demoState = "read";
var DEMO_EMAIL = { from: { displayName: "Jordan Ellis", emailAddress: "jordan.ellis@example.com" }, subject: "Moving out",
  body: "Hi,\n\nI'm writing to let you know I'll be moving out of Apartment 4B. I'm thinking the end of January if that works.\n\nThanks,\nJordan" };
function demoItem() {
  if (demoState === "none") return null;
  if (demoState === "compose") return { subject: { getAsync: function () {} } };
  var d = new Date(); d.setDate(d.getDate() - 1);
  return { from: DEMO_EMAIL.from, subject: DEMO_EMAIL.subject, dateTimeCreated: d, body: { getAsync: function (t, cb) { setTimeout(function () { cb({ status: "succeeded", value: DEMO_EMAIL.body }); }, 50); } } };
}
function renderDemoBar() {
  var bar = document.getElementById("demo"); bar.hidden = false; bar.innerHTML = "";
  bar.append(h("b", { text: "Demo outside Outlook: nothing is sent." }),
    h("div", { class: "chips" }, [["read", "Reading an email"], ["compose", "Writing a new email"], ["none", "Pinned, no email"]].map(function (s) {
      return h("button", { type: "button", class: "chip", "aria-pressed": demoState === s[0] ? "true" : "false", text: s[1], onclick: function () { demoState = s[0]; view = "main"; loadItem(); } });
    })));
}

/* ---------- Start ---------- */
document.getElementById("settingsBtn").addEventListener("click", function () { view = view === "settings" ? "main" : "settings"; render(); });
function start(inOutlook) {
  DEMO = !inOutlook;
  loadStore();
  if (!DEMO && Office.context.mailbox.addHandlerAsync && Office.EventType && Office.EventType.ItemChanged) {
    try { Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, function () { view = "main"; loadItem(); }); } catch (e) {}
  }
  loadItem();
}
if (window.Office && Office.onReady) {
  Office.onReady(function (info) { start(!!(info && info.host === Office.HostType.Outlook)); });
} else start(false);
})();
