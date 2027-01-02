// Run: node --test worker/test/checkup.test.mjs  (no network: Microsoft is faked)
// Regression tests from the January 2027 checkup.
import { test } from "node:test";
import assert from "node:assert/strict";
import worker, { conferenceReminders, homeroomRun, orderRows } from "../src/index.js";
import { text } from "../src/cells.js";
import { specialRows } from "../src/homerooms.js";
import { absenceRow, parentMail as absenceParentMail } from "../src/absences.js";
import { noticeRecipients } from "../src/forms.js";
import { loadPortal, makeToken, passwordHash, resetCache } from "../src/teachers.js";

const ORIGIN = "https://site.test";
const ENV = { ALLOWED_ORIGINS: ORIGIN, MAILBOX: "office@school.test", REPLY_TO: "office@school.test", SIGNATURE: "Office",
  WORKBOOK_PATH: "Forms.xlsx", TABLE: "Orders", TENANT_ID: "t", CLIENT_ID: "c", CLIENT_SECRET: "s", SETUP_KEY: "setup",
  MENU_URL: "https://site.test/menu.json", CONF_URL: "https://site.test/conf.json", FORMS_URL: "https://site.test/forms.json",
  FORM_NOTIFY: "office@school.test", TRANSCRIPT_NOTIFY: "office@school.test", TRANSCRIPT_FEE_ALUMNI: "10" };

function kv(initial = {}) {
  const m = new Map(Object.entries(initial));
  return { m, get: async (k) => m.get(k) ?? null, put: async (k, v) => { m.set(k, v); }, delete: async (k) => { m.delete(k); } };
}
const reply = (o, status = 200) => new Response(JSON.stringify(o), { status });

// answers: [[part of the address, (url, init) => Response]], first match wins.
function fake(answers) {
  const seen = { calls: [], mail: [], rows: [] };
  globalThis.fetch = async (url, init = {}) => {
    url = String(url); seen.calls.push(url);
    for (const [part, answer] of answers) if (url.includes(part)) { const r = await answer(url, init); if (r) return r; }
    if (url.includes("/oauth2/v2.0/token")) return reply({ access_token: "at", refresh_token: "rt", expires_in: 3600 });
    if (url.includes("/rows/add")) { seen.rows.push(JSON.parse(init.body).values); return reply({}, 201); }
    if (url.endsWith("/me/sendMail")) { seen.mail.push(JSON.parse(init.body).message); return new Response(null, { status: 202 }); }
    if (url.includes("/workbook/")) return reply({ values: [], text: [], value: [] });
    throw new Error("unexpected " + url);
  };
  return seen;
}
const post = (path, body, { ip = "1.1.1.1", headers = {} } = {}) => new Request("https://service.test" + path, {
  method: "POST", body: typeof body === "string" ? body : JSON.stringify(body),
  headers: { Origin: ORIGIN, "CF-Connecting-IP": ip, ...headers } });
const to = (m) => m.toRecipients[0].emailAddress.address;

test("typed text never reaches Excel as a formula, emails and lunch orders included", () => {
  assert.equal(text("+1 (301) 555-0100"), "'+1 (301) 555-0100");
  assert.equal(text(" =1+1"), "' =1+1");
  assert.equal(text("301-555-0100"), "301-555-0100");
  const order = { parent: { first: "=Pat", last: "Smith", email: "=a@b.co", phone: "+1 (301) 555-0100" },
    children: [{ name: "@Sam", grade: { label: "3rd Grade" }, price: 8, days: ["mon"], choices: { mon: "-Cheese" } }] };
  const row = orderRows(order, { week_start: "2027-01-11", days: [] }, "ABCDE", new Date("2027-01-05T15:00:00Z"))[0];
  assert.deepEqual([row[3], row[4], row[5], row[6], row[10]], ["'=Pat Smith", "'=a@b.co", "'+1 (301) 555-0100", "'@Sam", "'-Cheese"]);
  assert.match(row[15], /^=COUNTIF/); // the service's own formulas stay formulas
  const absence = absenceRow({ first: "Sam", last: "S", grade: "3rd Grade", from: "2027-01-11", to: "2027-01-11", reason: "Illness",
    details: "", parent: "Pat", email: "+x@b.co", phone: "1" }, "ABCDE", "now", null);
  assert.ok(absence.includes("'+x@b.co"));
});

test("a special price the office takes off the menu stops counting; past weeks and old usual prices stay", () => {
  const was = [["1/4/2027", "Fri", 8, 4], ["1/11/2027", "Fri", 8, 4], ["1/11/2027", "Mon", 7, 2]];
  const day = (key, prices) => ({ key, ...(prices ? { prices } : {}) });
  const menu = { prices: { regular: 8, preschool: 5, staff: 4 },
    weeks: [{ week_start: "2027-01-11", days: [day("mon", { regular: 9, preschool: 5, staff: 4 }), day("fri")] }] };
  assert.deepEqual(specialRows(menu, was),
    [['="1/4/2027"', "Fri", 8, 4], ['="1/11/2027"', "Mon", 8, 1], ['="1/11/2027"', "Mon", 7, 2]]);
});

const SCHED = { date: "2027-03-15", date_label: "Monday, March 15, 2027", teachers: [], slots: [] };
const families = (n) => [["Submitted", "Date", "Time", "Teacher", "Student", "Parent", "Email", "Phone", "Notes", "Booking #"],
  ...Array.from({ length: n }, (_, i) => ["", "3/15/2027", "9:00 AM", "Miss A", `S${i}`, `P${i}`, `p${i}@example.com`, "", "", `B${i}`])];

test("conference reminders: a big list goes out over several runs, under Cloudflare's 50 calls, each family once", async () => {
  const seen = fake([["/tables/Bookings/range", () => reply({ text: families(60) })]]);
  const env = { ...ENV, LUNCH_KV: kv({ ms_refresh: "rt" }) };
  const sent = [];
  for (let i = 0; i < 4; i++) {
    seen.calls.length = 0;
    const r = await conferenceReminders(env, SCHED);
    assert.ok(seen.calls.length < 40, `${seen.calls.length} calls`);
    sent.push(r.already_sent ? "done" : r.sent);
  }
  assert.deepEqual(sent, [25, 25, 10, "done"]);
  assert.equal(new Set(seen.mail.map(to)).size, 60);
  assert.equal(seen.mail.length, 60);
  assert.ok(![...env.LUNCH_KV.m.values()].some((v) => v.includes("@"))); // no addresses kept
});

test("reminders that failed are sent by the next run, and the ones that went out aren't sent again", async () => {
  let down = true;
  const seen = fake([["/tables/Bookings/range", () => reply({ text: families(3) })],
    ["/me/sendMail", (u, init) => (down && init.body.includes("p1@example.com") ? reply({ error: "busy" }, 503) : null)]]);
  const env = { ...ENV, LUNCH_KV: kv({ ms_refresh: "rt" }) };
  assert.equal((await conferenceReminders(env, SCHED)).ok, false);
  down = false;
  assert.equal((await conferenceReminders(env, SCHED)).sent, 1);
  assert.deepEqual(seen.mail.map(to), ["p0@example.com", "p2@example.com", "p1@example.com"]);
});

test("homeroom lists: a run where nothing could be sent isn't recorded as sent; a week sent before this change stays sent", async () => {
  let down = true;
  const orders = [["Submitted", "Week of", "Order #", "Parent", "Email", "Phone", "Student", "Grade", "Preschool", "Price per lunch",
    "Mon", "Tue", "Wed", "Thu", "Fri", "Lunches", "Total", "Notes"],
  ["", "1/11/2027", "A", "Pat", "", "", "Sam", "3rd Grade", "No", 8, "X", "", "", "", "", 1, 8, ""]];
  const teachers = [["Grade", "Teacher", "Email"], ["3rd Grade", "Mrs. T", "t@school.test"]];
  const seen = fake([["/menu.json", () => reply({ weeks: [] })], ["/worksheets?", () => reply({ value: ["Teachers", "Homerooms"].map((name) => ({ name })) })],
    ["/tables/Orders/", () => reply({ values: orders, text: orders })], ["Teachers/usedRange", () => reply({ values: teachers, text: teachers })],
    ["/me/sendMail", () => (down ? reply({}, 503) : null)]]);
  const env = { ...ENV, LUNCH_KV: kv({ ms_refresh: "rt", "homerooms:2027-01-04": "11" }) };
  const first = await homeroomRun(env, "2027-01-11");
  assert.deepEqual([first.ok, first.sent, first.emails], [false, 0, 1]);
  assert.ok(seen.calls.length < 15, `${seen.calls.length} calls`);
  down = false;
  assert.equal((await homeroomRun(env, "2027-01-11")).sent, 1);
  assert.equal((await homeroomRun(env, "2027-01-11")).already_sent, true);
  assert.equal((await homeroomRun(env, "2027-01-04")).already_sent, true);
});

const TR = { who: "alumni", student_first: "Pat", student_last: "Smith", birth_date: "1995-04-02", class_year: "2013", relation: "student",
  email: "pat@example.com", phone: "1", kind: "official", copies: "1", reason: "Personal", delivery: "pickup", consent: true, signature: "Pat Smith" };
const north = [["checkout.north.com", () => reply({ status: "Approved", body: { auth_guid: "G1", auth_amount: 10 } })]];
const CARD = { ...ENV, TRANSCRIPT_CARD: "on", NORTH_API_KEY: "k", NORTH_CHECKOUT_ID: "c", NORTH_PROFILE_ID: "p" };
const paid = (env) => worker.fetch(post("/transcript", { ...TR, pay_token: "t".repeat(30) }), env);

test("a paid transcript request that couldn't be saved or emailed can be sent again with the same payment", async () => {
  let down = true;
  const seen = fake([...north, ["graph.microsoft.com", () => { if (down) throw new Error("network"); }]]);
  const env = { ...CARD, LUNCH_KV: kv({ ms_refresh: "rt" }) };
  const fail = await paid(env);
  assert.equal(fail.status, 502);
  assert.match((await fail.json()).error, /won't be charged twice/);
  down = false;
  const again = await (await paid(env)).json();
  assert.equal(again.ok, true);
  assert.equal(seen.rows.length, 1);
  assert.equal((await (await paid(env)).json()).request_id, again.request_id); // and only once
  assert.equal(seen.rows.length, 1);
});

test("a paid transcript request still being saved isn't saved a second time", async () => {
  const seen = fake(north);
  assert.equal((await paid({ ...CARD, LUNCH_KV: kv({ ms_refresh: "rt", "trpaid:G1": "saving" }) })).status, 409);
  assert.equal(seen.rows.length, 0);
});

const FORM = { id: "trip", name: "Trip", sheet: "Trip", table: "Form_Trip", version: "v1", closed: false,
  questions: [{ key: "q1", label: "Bus?", type: "short", required: true, choices: [], help: "" }] };
const RESPONSE = { form: "trip", version: "v1", name: "Pat", email: "pat@example.com", answers: { q1: "yes" } };
const head = ["/headerRowRange", () => reply({ values: [["Received", "Response #", "Status", "Notes", "Name", "Email", "Bus?"]] })];

test("an email that fails after the row is saved doesn't make the form fail", async () => {
  const seen = fake([["/forms.json", () => reply({ forms: [FORM] })], head, ["/me/sendMail", () => { throw new Error("network"); }]]);
  const r = await worker.fetch(post("/form", RESPONSE), { ...ENV, LUNCH_KV: kv({ ms_refresh: "rt" }) });
  const d = await r.json();
  assert.deepEqual([r.status, d.ok, d.email_sent, seen.rows.length], [200, true, false, 1]);
});

test("one address gets at most 20 confirmations a day; the form is still saved and the office still told", async () => {
  const seen = fake([["/forms.json", () => reply({ forms: [FORM] })], head]);
  const env = { ...ENV, LUNCH_KV: kv({ ms_refresh: "rt" }) };
  for (let i = 0; i < 22; i++) {
    const d = await (await worker.fetch(post("/form", RESPONSE, { ip: `2.2.2.${i}` }), env)).json();
    assert.deepEqual([d.ok, d.email_sent], [true, i < 20]);
  }
  assert.equal(seen.rows.length, 22);
  assert.equal(seen.mail.filter((m) => to(m) === "office@school.test").length, 22);
});

test("signed-in teachers on the school's one connection aren't stopped after 10 forms; the public form is", async () => {
  const portal = { html: "", password: await passwordHash("pw"), forms: [{ ...FORM, id: "teacher-trip", notify: ["a@ibcministries.org"] }] };
  fake([["/forms.json", () => reply({ forms: [FORM] })], head, ["api.github.com", () => reply(portal)]]);
  resetCache();
  const env = { ...ENV, TEACHER_REPO: "o/r", TEACHER_REPO_TOKEN: "x", LUNCH_KV: kv({ ms_refresh: "rt" }) };
  const headers = { Authorization: "Bearer " + await makeToken(env, portal, "tp", 1) };
  for (let i = 0; i < 12; i++) {
    const r = await worker.fetch(post("/teachers/form", { ...RESPONSE, form: "teacher-trip" }, { headers }), env);
    assert.equal(r.status, 200);
    assert.equal((await worker.fetch(post("/form", RESPONSE), env)).status, i < 10 ? 200 : 429);
  }
  resetCache();
});

test("the portal: GitHub trouble uses the last copy for an hour, then says it isn't open rather than failing", async () => {
  let down = false;
  fake([["api.github.com", () => (down ? reply({}, 401) : reply({ password: "p", forms: [] }))]]);
  const env = { ...ENV, TEACHER_REPO: "o/r", TEACHER_REPO_TOKEN: "x", LUNCH_KV: kv() };
  resetCache();
  assert.equal((await loadPortal(env, 0)).password, "p");
  down = true;
  assert.equal((await loadPortal(env, 60000)).password, "p");
  assert.equal(await loadPortal(env, 3600001), null);
  resetCache();
  assert.equal((await worker.fetch(post("/teachers/login", { password: "p" }), env)).status, 503);
});

test("a private form with no list of its own goes to nobody, never to the general office list", () => {
  assert.deepEqual(noticeRecipients({ private: true, notify: [] }, ENV), []);
  assert.deepEqual(noticeRecipients({ private: true, notify: ["a@x.org"] }, ENV), ["a@x.org"]);
  assert.deepEqual(noticeRecipients({ notify: [] }, ENV), ["office@school.test"]);
});

test("the absence email says the teacher was told only when there is a teacher to tell", () => {
  const q = { first: "Sam", last: "S", grade: "3rd Grade", from: "2027-01-11", to: "2027-01-11", reason: "Illness", parent: "Pat", email: "p@x.org" };
  assert.match(absenceParentMail(q, "A", ENV, null, { teacher: "T", email: "t@x.org" }).message.body.content, /homeroom teacher have been told/);
  assert.match(absenceParentMail(q, "A", ENV).message.body.content, /The school office has been told/);
});

test("a body that is just null is a bad request, not a crash", async () => {
  fake([["/menu.json", () => reply({ weeks: [] })], ["/conf.json", () => reply(SCHED)], ["/forms.json", () => reply({ forms: [] })]]);
  const env = { ...ENV, TOUR_URL: "https://site.test/conf.json", LUNCH_KV: kv({ ms_refresh: "rt" }) };
  for (const path of ["/order", "/conference", "/tour", "/inquiry", "/absence", "/feedback", "/form", "/transcript", "/transcript/checkout"]) {
    assert.equal((await worker.fetch(post(path, "null"), env)).status, 400, path);
  }
});
