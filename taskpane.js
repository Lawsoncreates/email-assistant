// Outlook task pane: draft a reply or pull calendar events from the open email.
// Calls the Claude API directly with the user's own key, kept in this add-in's local storage only.
const MODEL = "claude-opus-5-5";
const $ = id => document.getElementById(id);
const DEFAULTS = { apiKey: "", name: "Lawson", tz: Intl.DateTimeFormat().resolvedOptions().timeZone, style: "" };
const KEY = "emailAssistantSettings";

function settings() { try { return { ...DEFAULTS, ...JSON.parse(localStorage.getItem(KEY) || "{}") }; } catch { return { ...DEFAULTS }; } }
function loadSettings() { const s = settings(); for (const k in DEFAULTS) $(k).value = s[k]; if (!s.apiKey) $("settings").open = true; }
function saveSettings() {
  const s = {}; for (const k in DEFAULTS) s[k] = $(k).value.trim();
  localStorage.setItem(KEY, JSON.stringify(s));
  $("saved").textContent = "Saved"; setTimeout(() => $("saved").textContent = "", 2000);
}

// ---------- the open email ----------
function bodyText(item) {
  return new Promise((res, rej) => item.body.getAsync(Office.CoercionType.Text, r => r.status === Office.AsyncResultStatus.Succeeded ? res(r.value) : rej(new Error(r.error?.message || "Couldn't read the email"))));
}
const isCompose = () => { const it = Office.context.mailbox.item; return !!it && typeof it.subject === "object" && typeof it.subject.getAsync === "function"; };
const getAsyncP = obj => new Promise((res) => obj.getAsync(r => res(r.status === Office.AsyncResultStatus.Succeeded ? r.value : null)));
async function openEmail() {
  const item = Office.context.mailbox.item;
  if (!item) throw new Error("Open an email first.");
  if (isCompose()) {
    // drafts / replies: the body holds what's written so far plus the quoted thread below it
    const subject = await getAsyncP(item.subject) || "";
    const to = ((await getAsyncP(item.to)) || []).map(t => `${t.displayName} <${t.emailAddress}>`).join(", ");
    const body = (await bodyText(item)).trim();
    return `(This is a draft I'm writing. Anything above the quoted thread is my draft so far.)\nSubject: ${subject}\nTo: ${to}\n\n${body}`.slice(0, 60000);
  }
  const from = item.from ? `${item.from.displayName} <${item.from.emailAddress}>` : "";
  const to = (item.to || []).map(t => `${t.displayName} <${t.emailAddress}>`).join(", ");
  const when = item.dateTimeCreated ? new Date(item.dateTimeCreated).toString() : "";
  const body = (await bodyText(item)).trim();
  return `Subject: ${item.subject || ""}\nFrom: ${from}\nTo: ${to}\nDate: ${when}\n\n${body}`.slice(0, 60000);
}
function insertIntoDraft(html) {
  return new Promise((res, rej) => Office.context.mailbox.item.body.prependAsync(html, { coercionType: Office.CoercionType.Html },
    r => r.status === Office.AsyncResultStatus.Succeeded ? res() : rej(new Error(r.error?.message || "Couldn't insert"))));
}

// ---------- Claude ----------
const EVENT_SCHEMA = {
  type: "object", additionalProperties: false, required: ["events", "note"],
  properties: {
    note: { type: "string", description: "Empty, or one short sentence if no agreed time was found or something is ambiguous." },
    events: { type: "array", items: {
      type: "object", additionalProperties: false,
      required: ["title", "date", "start_time", "end_time", "all_day", "timezone", "location", "status"],
      properties: {
        title: { type: "string" },
        date: { type: "string", description: "YYYY-MM-DD" },
        start_time: { type: "string", description: "HH:MM 24h in the stated time zone, empty if all-day" },
        end_time: { type: "string", description: "HH:MM 24h, empty if all-day" },
        all_day: { type: "boolean" },
        timezone: { type: "string", description: "IANA zone the time was stated in" },
        location: { type: "string" },
        status: { type: "string", enum: ["confirmed", "proposed"] }
      } } }
  }
};

async function callClaude(body) {
  const s = settings();
  if (!s.apiKey) { $("settings").open = true; throw new Error("Add your Claude API key in Settings below first."); }
  const r = await fetch("https://api.anthropic.com/v1/messages", {
    method: "POST",
    headers: {
      "content-type": "application/json",
      "x-api-key": s.apiKey,
      "anthropic-version": "2026-10-21",
      "anthropic-beta": "server-side-fallback-2026-07-01",
      "anthropic-dangerous-direct-browser-access": "true"
    },
    body: JSON.stringify({ model: MODEL, max_tokens: 16000, fallbacks: "default", ...body })
  });
  const j = await r.json();
  if (!r.ok) throw new Error(j?.error?.message || ("API error " + r.status));
  if (j.stop_reason === "refusal") throw new Error("Claude declined this request.");
  return j.content.filter(b => b.type === "text").map(b => b.text).join("").trim();
}
function today(tz) {
  return new Date().toLocaleString("en-US", { timeZone: tz, weekday: "long", year: "numeric", month: "long", day: "numeric", hour: "numeric", minute: "2-digit", timeZoneName: "short" });
}
async function draftReply(email, instruction) {
  const s = settings();
  const system = `You draft email replies for ${s.name}, a Vanderbilt sophomore recruiting for finance internships. Write only the reply body: greeting, body, and a short sign-off ("Best,\\n${s.name}"). No subject line, no signature block, no quoted text, no placeholders unless a fact is truly unknown (then use [brackets]).
Style: polite, formal, concise, warm; short paragraphs; no em dashes; never ask anyone to "vouch" for him; after he has applied somewhere, ask for "any support" rather than a referral. Do not invent facts, availability, or commitments; if the email asks for times and none were given, leave a [your availability] placeholder.
${s.style ? "Extra style notes from the user: " + s.style : ""}
Current date and time: ${today(s.tz)}.`;
  const user = `Here is the email (the most recent message is the one to answer; older ones may be quoted below it):\n\n<email>\n${email}\n</email>\n\n${instruction ? "What I want to say: " + instruction : "Write the most appropriate reply."}`;
  return await callClaude({ system, output_config: { effort: "low" }, messages: [{ role: "user", content: user }] });
}
async function findEvents(email) {
  const s = settings();
  const system = `You pull calendar events out of an email for ${s.name}. Return every meeting, call, interview, deadline or appointment with a specific date in the email. Mark status "confirmed" if both sides agreed to the time (or it is a booking confirmation/invite), "proposed" if it is only offered.
Resolve relative dates ("tomorrow", "Tuesday") against the current date: ${today(s.tz)}. Keep the time in the zone it was stated in and give that IANA zone; if no zone is stated, use ${s.tz}. If no end time is given, calls and coffees last 30 minutes, otherwise 60. Deadlines are all-day.
Title formats: "Call: First Last (Firm)", "Coffee: First Last (Firm)", "Zoom: First Last (Firm)", "Interview: Firm - Program (Interviewer)", otherwise "Meeting: ...". Location: the place, the meeting link, or "Phone: you call First (number)" / "Phone: First calls you (number)".`;
  const txt = await callClaude({ system, output_config: { effort: "low", format: { type: "json_schema", schema: EVENT_SCHEMA } }, messages: [{ role: "user", content: `<email>\n${email}\n</email>` }] });
  return JSON.parse(txt);
}

// ---------- Google Calendar link ----------
const pad = s => s.replace(/[-:]/g, "");
function nextDay(d) { const t = new Date(d + "T12:00:00Z"); t.setUTCDate(t.getUTCDate() + 1); return t.toISOString().slice(0, 10); }
function calendarUrl(ev) {
  const p = new URLSearchParams({ action: "TEMPLATE", text: ev.title });
  if (ev.all_day || !ev.start_time) p.set("dates", `${pad(ev.date)}/${pad(nextDay(ev.date))}`);
  else {
    p.set("dates", `${pad(ev.date)}T${pad(ev.start_time)}00/${pad(ev.date)}T${pad(ev.end_time || ev.start_time)}00`);
    if (ev.timezone) p.set("ctz", ev.timezone);
  }
  if (ev.location) p.set("location", ev.location);
  return "https://calendar.google.com/calendar/render?" + p.toString();
}
function openUrl(url) {
  if (Office.context.ui?.openBrowserWindow && Office.context.requirements.isSetSupported("OpenBrowserWindowApi", "1.1")) Office.context.ui.openBrowserWindow(url);
  else window.open(url, "_blank");
}

// ---------- UI ----------
function el(tag, props = {}, ...kids) {
  const n = document.createElement(tag);
  for (const [k, v] of Object.entries(props)) {
    if (k === "class") n.className = v; else if (k.startsWith("on")) n[k] = v;
    else if (k === "value") n.value = v ?? ""; else n.setAttribute(k, v);
  }
  for (const c of kids.flat()) if (c != null && c !== false) n.append(c);
  return n;
}
const show = (...kids) => $("out").replaceChildren(...kids);
const escHtml = s => s.replace(/[&<>]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;" }[c]));

async function onReply() {
  show(el("p", { class: "muted" }, "Writing…"));
  try {
    const text = await draftReply(await openEmail(), $("instr").value.trim());
    const out = el("textarea", { value: text });
    const msg = el("p", { class: "muted" }, isCompose() ? "Edit here if you like, then insert it. You press Send yourself." : "Edit here if you like, then open it as a reply. You press Send yourself.");
    const toHtml = () => escHtml(out.value).split(/\n/).map(l => l ? `<div>${l}</div>` : "<div><br></div>").join("") + "<div><br></div>";
    const actions = isCompose()
      ? [el("button", { class: "primary", onclick: async () => {
          try { await insertIntoDraft(toHtml()); msg.textContent = "Added to the top of your draft. Review it, then press Send yourself."; }
          catch (e) { msg.textContent = String(e.message || e); }
        } }, "Insert into draft")]
      : [el("button", { class: "primary", onclick: () => {
          Office.context.mailbox.item.displayReplyForm({ htmlBody: toHtml() });
          msg.textContent = "Opened as a reply. Review it, then press Send yourself.";
        } }, "Open as reply"),
        el("button", { onclick: () => {
          Office.context.mailbox.item.displayReplyAllForm({ htmlBody: toHtml() });
          msg.textContent = "Opened as reply all. Review it, then press Send yourself.";
        } }, "Reply all")];
    show(out, el("div", { class: "row" },
      ...actions,
      el("button", { onclick: async () => { out.select(); try { await navigator.clipboard.writeText(out.value); } catch { document.execCommand("copy"); } msg.textContent = "Copied."; } }, "Copy"),
      el("button", { onclick: onReply }, "Redo")), msg);
  } catch (e) { show(el("p", { class: "err" }, String(e.message || e))); }
}

async function onEvents() {
  show(el("p", { class: "muted" }, "Reading the email…"));
  try {
    const { events = [], note = "" } = await findEvents(await openEmail());
    const noteEl = note ? el("p", { class: "muted" }, note) : null;
    if (!events.length) return show(el("p", {}, "No date or time found in this email."), noteEl);
    show(noteEl, ...events.map(ev => {
      const f = {}; const inp = (k, type = "text") => (f[k] = el("input", { type, value: ev[k] }));
      return el("div", { class: "ev" },
        el("b", {}, ev.title), ev.status === "proposed" ? el("span", { class: "tag" }, "only proposed") : null,
        el("label", {}, "Title"), inp("title"),
        el("div", { class: "grid" },
          el("div", {}, el("label", {}, "Date"), inp("date", "date")),
          el("div", {}, el("label", {}, "Time zone"), inp("timezone")),
          el("div", {}, el("label", {}, "Start"), inp("start_time", "time")),
          el("div", {}, el("label", {}, "End"), inp("end_time", "time"))),
        el("label", {}, "Location"), inp("location"),
        el("div", { class: "row" }, el("button", { class: "primary", onclick: () => {
          const e2 = { ...ev }; for (const k in f) e2[k] = f[k].value.trim(); e2.all_day = !e2.start_time;
          openUrl(calendarUrl(e2));
        } }, "Open in Google Calendar")));
    }), el("p", { class: "muted" }, "Google Calendar opens with this filled in. Click Save there to add it."));
  } catch (e) { show(el("p", { class: "err" }, String(e.message || e))); }
}

Office.onReady(() => {
  loadSettings();
  $("saveBtn").onclick = saveSettings;
  $("replyBtn").onclick = onReply;
  $("eventBtn").onclick = onEvents;
  // pinned pane: clear old results when you switch emails
  try { Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, () => show()); } catch {}
});
