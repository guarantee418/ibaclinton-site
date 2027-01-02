// Hot lunch order service for ibaclinton.com (Cloudflare Worker).
//
//   POST /order     an order from The Kings Corner form: checked against the published menu,
//                   added to the "Orders" table of the office workbook, confirmation emailed
//   GET  /conferences  which conference times are taken, by teacher (no names)
//   POST /conference   a parent-teacher conference booking (src/conferences.js): checked against the
//                   published schedule, added to the Conferences tab of the office workbook, emailed
//   GET  /tours        how many families have signed up for each tour (no names)
//   POST /tour         a school tour sign-up (src/tours.js): checked against the published tours,
//                   refused when the tour is full, added to the Tours tab of the office workbook, emailed
//   POST /inquiry      a Request Info form (src/inquiries.js): added to the Inquiries tab of the office
//                   workbook, emailed to the family (confirmation) and the office
//   POST /absence      a Report Student Absence form (src/absences.js): added to the Absences tab of the office
//                   workbook, emailed to the parent (confirmation) and the office, Cc the homeroom teacher
//   POST /feedback     a Feedback for Administration form from The Kings Corner (src/feedback.js): added to
//                   the Feedback tab of the office workbook (no email)
//   POST /form         a form the office added to a Kings Corner section (src/forms.js): checked against the
//                   published site/forms/forms.json, added to that form's own tab of the office workbook (made by
//                   the first response), emailed to the person (confirmation) and FORM_NOTIFY
//   POST /teachers/login, GET /teachers/portal, GET /teachers/file/..., POST /teachers/form
//                   the hidden, password-protected Teacher Portal (src/teachers.js); its content and files are
//                   read from a private repo, and its forms are saved and emailed like /form
//   GET  /transcripts  the transcript fees and the payment link (no names)
//   POST /transcript/checkout  checks an alumni request and opens a North card-payment session (when card pay is on)
//   POST /transcript   a transcript request (src/transcripts.js): added to the Transcripts tab of the office
//                   workbook, emailed to the requester and the office
//   GET  /health    {"ok":true,"connected":true|false}: whether the Microsoft sign-in works right now
//   GET  /connect   one-time Microsoft sign-in by the office mailbox (needs ?key=SETUP_KEY)
//   GET  /callback  Microsoft sends the sign-in back here
//   POST /admin     upkeep, needs header X-Setup-Key: {"action":"setup"} adds the Teachers,
//                   Homerooms and Gradelink tabs (and the Conferences tab) to the workbook if missing (and, with
//                   "teacher_emails", fills blank teacher emails); {"action":"homerooms","week":"YYYY-MM-DD",
//                   "test_to":"someone@..."} sends that week's homeroom emails to test_to only;
//                   {"action":"homeroom_menus"} rewrites the menu list on the Homerooms tab from the website's menu;
//                   {"action":"delete_test_booking","id":"ABCDE"} removes one conference booking whose
//                   student is "TEST..."; {"action":"delete_test_order","id":"ABCDE"} removes a lunch order
//                   whose rows are all "TEST..." (Actions -> "Delete a TEST booking or lunch order");
//                   {"action":"delete_test_transcript","id":"ABCDE"} removes one transcript request whose
//                   student is "TEST..."; {"action":"delete_test_inquiry","id":"ABCDE"} likewise one inquiry;
//                   {"action":"delete_test_feedback","id":"ABCDE"} one feedback response whose name is "TEST...";
//                   {"action":"delete_test_absence","id":"ABCDE"} one absence report whose student is "TEST...";
//                   {"action":"form_notes"} rewrites the reminder beside each office-added form's tab (who gets it);
//                   {"action":"delete_test_form","id":"ABCDE"} one form response whose name is "TEST..." (and a
//                   "TEST..." form's tab once it is empty)
//   Tour sign-ups, inquiries and transcript requests are also copied to Monday.com boards when the
//   MONDAY_TOKEN secret is set (src/monday.js); {"action":"monday","board":"tour"} makes a board (one per call:
//   a Worker may make only 50 outside requests at a time).
//   cron            Mondays 7:00 AM Eastern: homeroom lunch lists to teachers (src/homerooms.js); on the conference
//                   day, 7:00 AM Eastern: each family's conference reminder (src/conferences.js reminderMails);
//                   {"action":"conference_reminders","send":"test","test_to":"..."} sends one sample, "now" the real ones once
//
// Microsoft 365 access is delegated: the Worker acts only as the mailbox in MAILBOX
// (send mail as that user, edit that user's OneDrive files). It never sees a password;
// it keeps Microsoft's refresh token in KV. See worker/README.md for setup.

import { TABLE as CONF_TABLE, bookingRow, conflict, deleteTestBooking, ensureConferenceTab, parentMail, readBookingDetails, readBookings, scheduleMails, takenSlots, teacherEmail, teacherSlots, normName, normTime,
  teacherMail, validateBooking, reminderDay, reminderMails } from "./conferences.js";
import { TABLE as TOUR_TABLE, COLUMNS as TOUR_COLUMNS, addMissingColumns as addTourColumns, deleteTestSignup, ensureTourTab, familyMail, officeMail, readSignups, signupRow, takenCounts,
  tourConflict, validateSignup } from "./tours.js";
import { TABLE as INQUIRY_TABLE, deleteTestInquiry, ensureInquiryTab, familyMail as inquiryFamilyMail, inquiryRow,
  officeMail as inquiryOfficeMail, validateInquiry } from "./inquiries.js";
import { TABLE as ABSENCE_TABLE, absenceRow, addAbsenceColumns, deleteTestAbsence, documentCell, documentPath, ensureAbsenceTab,
  homeroomFor, officeMail as absenceOfficeMail, parentMail as absenceParentMail, teacherMail as absenceTeacherMail,
  validateAbsence, validateDocument } from "./absences.js";
import { ensureStaffTab, isStaffFamily, readStaffFamilies } from "./staff.js";
import { checkGradelink, ensureGradelinkTab, resetWeekBoxes, tryGradelink } from "./gradelink.js";
import { TABLE as FEEDBACK_TABLE, deleteTestFeedback, ensureFeedbackTab, feedbackRow, validateFeedback } from "./feedback.js";
import { bookSlot, readSlots, slotAnswer, slotTaken } from "./forms.js";
import { approvalMail, approvalsFor, confirmationMail as formMail, deleteTestResponse, noticeMail as formNotice,
  noticeRecipients, responseRow, rewriteNotes, saveResponse, validateResponse } from "./forms.js";
import { file as teacherFile, loadPortal as loadTeacherPortal, login as teacherLogin, portalPage as teacherPortal,
  signedIn as teacherSignedIn } from "./teachers.js";
import { TABLE as TRANSCRIPT_TABLE, cardAmount, checkPayment, deleteTestRequest, ensureTranscriptTab, needsCard, openCheckout,
  officeMail as transcriptOfficeMail, requestRow, requesterMail, settings as transcriptSettings, validateRequest } from "./transcripts.js";
import { BOARDS as MONDAY_BOARDS, addFormToMonday, addToMonday, deleteFormItem, deleteFromMonday, setupMonday } from "./monday.js";
import { STEPS as ORGANIZE_STEPS, deleteEmptyTab, inspect as inspectWorkbook, organize as organizeWorkbook } from "./guide.js";
import { TOTAL_FORMULA, fixTotals, checkHomerooms, ensureTabs, fillTeacherEmails, weekCounts, homeroomMails, homeroomMenus, mondayToSend, readTeachers,
  readWeek } from "./homerooms.js";
import { text } from "./cells.js";
import { deleteDuplicateOrder, fillBlankWeek } from "./orderfix.js";

const SCOPES = "offline_access User.Read Mail.Send Files.ReadWrite";
const DAY_KEYS = ["mon", "tue", "wed", "thu", "fri"];
const MAX_CHILDREN = 8;
const GRAPH = "https://graph.microsoft.com/v1.0";

export default {
  async fetch(request, env, ctx) {
    const url = new URL(request.url);
    const cors = corsHeaders(request, env);
    try {
      if (request.method === "OPTIONS") return new Response(null, { status: 204, headers: cors });
      if (url.pathname === "/health") {
        return json({ ok: true, connected: !!(await accessToken(env)) }, 200, cors);
      }
      if (url.pathname === "/connect" && request.method === "GET") return connect(url, env);
      if (url.pathname === "/callback" && request.method === "GET") return callback(url, env);
      if (url.pathname === "/order" && request.method === "POST") return await order(request, env, cors);
      if (url.pathname === "/conferences" && request.method === "GET") return await conferences(env, cors);
      if (url.pathname === "/conference" && request.method === "POST") return await conference(request, env, cors);
      if (url.pathname === "/tours" && request.method === "GET") return await tours(env, cors);
      if (url.pathname === "/tour" && request.method === "POST") return await tour(request, env, cors, ctx);
      if (url.pathname === "/inquiry" && request.method === "POST") return await inquiry(request, env, cors, ctx);
      if (url.pathname === "/absence" && request.method === "POST") return await absence(request, env, cors);
      if (url.pathname === "/feedback" && request.method === "POST") return await feedback(request, env, cors);
      if (url.pathname === "/form" && request.method === "POST") {
        return await formResponse(request, env, cors, async () => loadJson(env.FORMS_URL), ctx);
      }
      if (url.pathname === "/teachers/login" && request.method === "POST") return await teacherLogin(request, env, cors, json);
      if (url.pathname === "/teachers/portal" && request.method === "GET") return await teacherPortal(request, env, cors, json);
      if (url.pathname.startsWith("/teachers/file/") && request.method === "GET") return await teacherFile(url, env);
      if (url.pathname === "/teachers/form" && request.method === "POST") {
        if (!cors["Access-Control-Allow-Origin"]) return json({ ok: false, error: "Not allowed" }, 403, cors);
        const portal = await teacherSignedIn(request, env, cors, json);
        if (portal instanceof Response) return portal;
        return await formResponse(request, { ...env, FORM_NOTIFY: env.TEACHER_FORM_NOTIFY || env.FORM_NOTIFY }, cors,
          async () => ({ forms: portal.forms }), ctx, true);
      }
      if (url.pathname === "/teachers/slots" && request.method === "GET") {
        if (!cors["Access-Control-Allow-Origin"]) return json({ ok: false, error: "Not allowed" }, 403, cors);
        const portal = await teacherSignedIn(request, env, cors, json);
        if (portal instanceof Response) return portal;
        return await formTakenSlots(env, cors, portal.forms, url.searchParams.get("form"));
      }
      if (url.pathname === "/transcripts" && request.method === "GET") return transcripts(env, cors);
      if (url.pathname === "/transcript" && request.method === "POST") return await transcript(request, env, cors, ctx);
      if (url.pathname === "/transcript/checkout" && request.method === "POST") return await transcriptCheckout(request, env, cors);
      if (url.pathname === "/admin" && request.method === "POST") return await admin(request, env);
      return json({ ok: false, error: "Not found" }, 404, cors);
    } catch (err) {
      console.error(err && err.stack || err);
      return json({ ok: false, error: "Something went wrong on our end" }, 500, cors);
    }
  },

  async scheduled(event, env, ctx) {
    const now = new Date(event.scheduledTime);
    const week = mondayToSend(now);
    if (week) ctx.waitUntil(homeroomRun(env, week).then((r) => console.log("homerooms", JSON.stringify(r))));
    // Conference day, 7 AM Eastern: each family's reminder (once; KV remembers it was sent).
    ctx.waitUntil(loadJson(env.CONF_URL).then((schedule) => reminderDay(schedule, now) ? conferenceReminders(env, schedule) : null)
      .then((r) => r && console.log("conference reminders", JSON.stringify(r)))
      .catch((err) => console.error("conference reminders", err && err.message)));
  },
};

// ------------------------------------------------------------------ homeroom lists and upkeep
function workbook(token, env) {
  const base = `/me/drive/root:/${encodePath(env.WORKBOOK_PATH)}:/workbook`;
  return (method, sub, body) => graph(token, method, base + sub, body);
}

// The menu list on the Homerooms tab (row 6 shows the week's meals from it). Never fails the caller.
async function refreshMenus(call, env) {
  try { return await homeroomMenus(call, await loadMenu(env)); } catch (err) { console.error("homeroom menus", err); return null; }
}

// Reminder emails for the conference day (see reminderMails). Each family's goes out once, unless it is a test.
export async function conferenceReminders(env, schedule, testTo = "") {
  if (!schedule || !schedule.date) return { ok: false, error: "no conference schedule" };
  const key = `confremind:${schedule.date}`;
  if (!testTo && (await sentState(env, key)).done) return { ok: true, date: schedule.date, already_sent: true };
  const token = await accessToken(env);
  if (!token) return { ok: false, error: "not connected" };
  const bookings = (await readBookingDetails(workbook(token, env))) || [];
  const mails = reminderMails(schedule, bookings, env, { testTo });
  const r = testTo ? await sendTest(token, mails, "conference reminder") : await sendOnce(env, token, key, mails, "conference reminder");
  return { ok: r.left === 0, date: schedule.date, families: mails.length, ...r };
}

export async function homeroomRun(env, week, testTo = "") {
  const key = `homerooms:${week}`;
  if (!testTo && (await sentState(env, key)).done) return { ok: true, week, already_sent: true };
  const token = await accessToken(env);
  if (!token) return { ok: false, error: "not connected" };
  const call = workbook(token, env);
  const added = await ensureTabs(call);
  await refreshMenus(call, env);
  const students = await readWeek(call, week);
  const teachers = await readTeachers(call);
  const mails = homeroomMails(students, teachers, week, env, testTo);
  const r = testTo ? await sendTest(token, mails, "homeroom mail") : await sendOnce(env, token, key, mails, "homeroom mail");
  return { ok: r.left === 0, week, tabs_added: added, students: students.length, emails: mails.length, ...r,
    grades_without_email: teachers.filter((t) => !t.email).length };
}

async function admin(request, env) {
  if (!env.SETUP_KEY || request.headers.get("X-Setup-Key") !== env.SETUP_KEY) return json({ ok: false, error: "Not allowed" }, 403, {});
  let body = {};
  try { body = JSON.parse(await request.text() || "{}") || {}; } catch { return json({ ok: false, error: "Bad request" }, 400, {}); }
  if (body.action === "setup") {
    const token = await accessToken(env);
    if (!token) return json({ ok: false, error: "not connected" }, 503, {});
    const call = workbook(token, env);
    const added = await ensureTabs(call);
    if (await ensureConferenceTab(call)) added.push("Conferences");
    if (await ensureTourTab(call)) added.push("Tours");
    if (await ensureTranscriptTab(call)) added.push("Transcripts");
    if (await ensureInquiryTab(call)) added.push("Inquiries");
    if (await ensureFeedbackTab(call)) added.push("Feedback");
    const absenceErrors = [];
    if (await ensureAbsenceTab(call)) added.push("Absences");
    else if (await addAbsenceColumns(call, (e) => absenceErrors.push(e))) added.push("Absences: Document column");
    if (await ensureStaffTab(call)) added.push("Staff Families");
    if (await ensureGradelinkTab(call)) added.push("Gradelink");
    const filled = body.teacher_emails ? await fillTeacherEmails(call, body.teacher_emails) : 0;
    return json({ ok: true, tabs_added: added, absence_columns: absenceErrors.length ? absenceErrors : "ok", teacher_emails_filled: filled, homerooms_tab: await checkHomerooms(call),
      gradelink_tab: await checkGradelink(call) }, 200, {});
  }
  if (body.action === "monday") { // makes one Monday.com board ("board": inquiry, tour, transcript) and its columns if missing
    if (!env.MONDAY_TOKEN) return json({ ok: false, error: "no MONDAY_TOKEN" }, 400, {});
    if (!MONDAY_BOARDS[body.board]) return json({ ok: false, error: `board must be one of ${Object.keys(MONDAY_BOARDS).join(", ")}` }, 400, {});
    try { return json({ ok: true, ...(await setupMonday(env, body.board)) }, 200, {}); }
    catch (err) { return json({ ok: false, error: String(err && err.message || err) }, 502, {}); }
  }
  if (body.action === "weeks") { // how many order rows per week (no names), for checking the workbook
    const token = await accessToken(env);
    if (!token) return json({ ok: false, error: "not connected" }, 503, {});
    return json({ ok: true, weeks: await weekCounts(workbook(token, env)) }, 200, {});
  }
  if (body.action === "week_boxes") { // the Kitchen, Homerooms and Gradelink week boxes get their formulas back
    const token = await accessToken(env);
    if (!token) return json({ ok: false, error: "not connected" }, 503, {});
    return json({ ok: true, weeks: await resetWeekBoxes(workbook(token, env)) }, 200, {});
  }
  if (body.action === "gradelink") { // what the Gradelink tab shows for a week (counts and totals, no names)
    if (body.week && !/^\d{4}-\d{2}-\d{2}$/.test(body.week)) return json({ ok: false, error: "week must be YYYY-MM-DD" }, 400, {});
    const token = await accessToken(env);
    if (!token) return json({ ok: false, error: "not connected" }, 503, {});
    const call = workbook(token, env);
    const weeks = await weekCounts(call);
    const rowsFor = (text) => { const m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(String(text || "").trim());
      return m ? weeks[`${m[3]}-${m[1].padStart(2, "0")}-${m[2].padStart(2, "0")}`] || 0 : null; };
    return json({ ok: true, ...(await tryGradelink(call, body.week || "", rowsFor)) }, 200, {});
  }
  if (body.action === "homeroom_menus") { // the menu list on the Homerooms tab, after the office saves a menu
    const token = await accessToken(env);
    if (!token) return json({ ok: false, error: "not connected" }, 503, {});
    const weeks = await refreshMenus(workbook(token, env), env);
    return json({ ok: weeks !== null, menu_weeks: weeks }, weeks === null ? 500 : 200, {});
  }
  if (body.action === "delete_empty_tab") { // removes a retired tab, only when its table has no rows with data
    const token = await accessToken(env);
    if (!token) return json({ ok: false, error: "not connected" }, 503, {});
    const expect = Number.isInteger(body.expect_rows) && body.expect_rows >= 0 ? body.expect_rows : 0;
    const r = await deleteEmptyTab(workbook(token, env), body.tab, expect);
    return json({ ok: !r.error, ...r }, r.error ? 400 : 200, {});
  }
  if (body.action === "inspect") { // the workbook's tabs, tables and notes (no rows), see src/guide.js
    const token = await accessToken(env);
    if (!token) return json({ ok: false, error: "not connected" }, 503, {});
    const part = Number(body.part) || 1;
    if (!Number.isInteger(part) || part < 1) return json({ ok: false, error: "part must be 1, 2, ..." }, 400, {});
    return json({ ok: true, ...(await inspectWorkbook(workbook(token, env), part)) }, 200, {});
  }
  if (body.action === "organize") { // one step of tidying the workbook ("step": order, guide, ...), see src/guide.js
    if (!ORGANIZE_STEPS.includes(body.step)) return json({ ok: false, error: `step must be one of ${ORGANIZE_STEPS.join(", ")}` }, 400, {});
    const token = await accessToken(env);
    if (!token) return json({ ok: false, error: "not connected" }, 503, {});
    return json({ ok: true, step: body.step, done: await organizeWorkbook(workbook(token, env), body.step) }, 200, {});
  }
  if (body.action === "form_notes") { // rewrites the reminder beside each form's tab (who gets it, approvals)
    const token = await accessToken(env);
    if (!token) return json({ ok: false, error: "not connected" }, 503, {});
    const kings = ((await loadJson(env.FORMS_URL)).forms || []);
    const portal = await loadTeacherPortal(env);
    const done = await rewriteNotes(workbook(token, env), env.LUNCH_KV, kings, env);
    if (portal) done.push(...await rewriteNotes(workbook(token, env), env.LUNCH_KV, portal.forms || [],
      { ...env, FORM_NOTIFY: env.TEACHER_FORM_NOTIFY || env.FORM_NOTIFY }));
    return json({ ok: true, done }, 200, {});
  }
  if (body.action === "menu") { // how fetching the menu goes, hop by hop (no secrets)
    const hops = [];
    let next = env.MENU_URL;
    for (let i = 0; i < 5 && next; i++) {
      try {
        const r = await fetch(next, { redirect: "manual" });
        const loc = r.headers.get("Location");
        hops.push({ url: next, status: r.status, type: r.headers.get("Content-Type"), location: loc });
        next = loc ? new URL(loc, next).toString() : "";
      } catch (err) { hops.push({ url: next, error: String(err && err.message || err) }); next = ""; }
    }
    return json({ ok: true, hops }, 200, {});
  }
  if (body.action === "delete_test_booking") { // removes one conference booking whose student is "TEST..."
    const id = String(body.id || "").trim().toUpperCase();
    if (!/^[A-Z0-9]{5}$/.test(id)) return json({ ok: false, error: "id (the 5-letter booking number) is required" }, 400, {});
    const token = await accessToken(env);
    if (!token) return json({ ok: false, error: "not connected" }, 503, {});
    const r = await deleteTestBooking(workbook(token, env), id);
    return json({ ok: r.deleted, id, ...r }, r.deleted ? 200 : 400, {});
  }
  if (body.action === "delete_test_signup") { // removes one tour sign-up whose parent is "TEST..."
    const id = String(body.id || "").trim().toUpperCase();
    if (!/^[A-Z0-9]{5}$/.test(id)) return json({ ok: false, error: "id (the 5-letter sign-up number) is required" }, 400, {});
    const token = await accessToken(env);
    if (!token) return json({ ok: false, error: "not connected" }, 503, {});
    const r = await deleteTestSignup(workbook(token, env), id);
    if (r.deleted) r.monday_deleted = await deleteFromMonday(env, "tour", id);
    return json({ ok: r.deleted, id, ...r }, r.deleted ? 200 : 400, {});
  }
  if (body.action === "delete_test_transcript") { // removes one transcript request whose student is "TEST..."
    const id = String(body.id || "").trim().toUpperCase();
    if (!/^[A-Z0-9]{5}$/.test(id)) return json({ ok: false, error: "id (the 5-letter request number) is required" }, 400, {});
    const token = await accessToken(env);
    if (!token) return json({ ok: false, error: "not connected" }, 503, {});
    const r = await deleteTestRequest(workbook(token, env), id);
    if (r.deleted) r.monday_deleted = await deleteFromMonday(env, "transcript", id);
    return json({ ok: r.deleted, id, ...r }, r.deleted ? 200 : 400, {});
  }
  if (body.action === "delete_test_inquiry") { // removes one Request Info inquiry whose student is "TEST..."
    const id = String(body.id || "").trim().toUpperCase();
    if (!/^[A-Z0-9]{5}$/.test(id)) return json({ ok: false, error: "id (the 5-letter request number) is required" }, 400, {});
    const token = await accessToken(env);
    if (!token) return json({ ok: false, error: "not connected" }, 503, {});
    const r = await deleteTestInquiry(workbook(token, env), id);
    if (r.deleted) r.monday_deleted = await deleteFromMonday(env, "inquiry", id);
    return json({ ok: r.deleted, id, ...r }, r.deleted ? 200 : 400, {});
  }
  if (body.action === "delete_test_absence") { // removes one absence report whose student is "TEST..."
    const id = String(body.id || "").trim().toUpperCase();
    if (!/^[A-Z0-9]{5}$/.test(id)) return json({ ok: false, error: "id (the 5-letter report number) is required" }, 400, {});
    const token = await accessToken(env);
    if (!token) return json({ ok: false, error: "not connected" }, 503, {});
    const r = await deleteTestAbsence(workbook(token, env), id);
    return json({ ok: r.deleted, id, ...r }, r.deleted ? 200 : 400, {});
  }
  if (body.action === "delete_test_feedback") { // removes one feedback response whose name is "TEST..."
    const id = String(body.id || "").trim().toUpperCase();
    if (!/^[A-Z0-9]{5}$/.test(id)) return json({ ok: false, error: "id (the 5-letter feedback number) is required" }, 400, {});
    const token = await accessToken(env);
    if (!token) return json({ ok: false, error: "not connected" }, 503, {});
    const r = await deleteTestFeedback(workbook(token, env), id);
    return json({ ok: r.deleted, id, ...r }, r.deleted ? 200 : 400, {});
  }
  if (body.action === "delete_test_form") { // removes one form response whose name is "TEST..."
    const id = String(body.id || "").trim().toUpperCase();
    if (!/^[A-Z0-9]{5}$/.test(id)) return json({ ok: false, error: "id (the 5-letter response number) is required" }, 400, {});
    const token = await accessToken(env);
    if (!token) return json({ ok: false, error: "not connected" }, 503, {});
    const where = JSON.parse((await env.LUNCH_KV.get(`formresp:${id}`)) || "null");
    const r = await deleteTestResponse(workbook(token, env), env.LUNCH_KV, id);
    if (r.deleted && where && where.monday) r.monday_deleted = await deleteFormItem(env, where.monday);
    return json({ ok: r.deleted, id, ...r }, r.deleted ? 200 : 400, {});
  }
  if (body.action === "delete_test_order") { // removes a lunch order whose rows are all "TEST..."
    const id = String(body.id || "").trim().toUpperCase();
    if (!/^[A-Z0-9]{5}$/.test(id)) return json({ ok: false, error: "id (the 5-letter order number) is required" }, 400, {});
    const token = await accessToken(env);
    if (!token) return json({ ok: false, error: "not connected" }, 503, {});
    const r = await deleteTestOrder(workbook(token, env), env.TABLE || "Orders", id);
    return json({ ok: r.deleted > 0, id, ...r }, r.deleted > 0 ? 200 : 400, {});
  }
  if (body.action === "delete_duplicate_order") { // removes a lunch order that only repeats another order's rows
    const id = String(body.id || "").trim().toUpperCase();
    if (!/^[A-Z0-9]{5}$/.test(id)) return json({ ok: false, error: "id (the 5-letter order number) is required" }, 400, {});
    const token = await accessToken(env);
    if (!token) return json({ ok: false, error: "not connected" }, 503, {});
    const r = await deleteDuplicateOrder(workbook(token, env), env.TABLE || "Orders", id);
    return json({ ok: r.deleted > 0, id, ...r }, r.deleted > 0 ? 200 : 400, {});
  }
  if (body.action === "fill_blank_week") { // office-typed order rows with no "Week of" get that week (and price)
    const week = String(body.week || ""), price = Number(body.price);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(week) || !(price > 0 && price <= 20)) {
      return json({ ok: false, error: "week (YYYY-MM-DD) and price (e.g. 8) are required" }, 400, {});
    }
    const token = await accessToken(env);
    if (!token) return json({ ok: false, error: "not connected" }, 503, {});
    const r = await fillBlankWeek(workbook(token, env), env.TABLE || "Orders", week, price);
    return json({ ok: r.filled > 0, week, ...r }, r.filled > 0 ? 200 : 400, {});
  }
  if (body.action === "conference_schedules") { // each teacher's conference day by email ("send": test, now or final)
    const send = String(body.send || ""), to = String(body.test_to || "").trim();
    if (!["test", "now", "final"].includes(send)) return json({ ok: false, error: "send must be test, now or final" }, 400, {});
    if (send === "test" && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(to)) return json({ ok: false, error: "test_to is required for a test" }, 400, {});
    const schedule = await loadJson(env.CONF_URL);
    if (!schedule || !schedule.date || !(schedule.slots || []).length) return json({ ok: false, error: "no conference schedule" }, 400, {});
    if (send === "final" && Date.now() <= Date.parse(schedule.deadline || 0)) {
      return json({ ok: false, error: `sign-up is still open until ${schedule.deadline_label}; send "final" after that` }, 400, {});
    }
    const sentKey = `confsched:${schedule.date}:${send}`;
    if (send !== "test" && (await sentState(env, sentKey)).done) return json({ ok: true, date: schedule.date, already_sent: true }, 200, {});
    const token = await accessToken(env);
    if (!token) return json({ ok: false, error: "not connected" }, 503, {});
    const call = workbook(token, env);
    const bookings = (await readBookingDetails(call)) || [];
    const { mails, missing } = scheduleMails(schedule, bookings, await readTeachers(call), env,
      { testTo: send === "test" ? to : "", final: send === "final" });
    // A test sends two samples only: the first teacher and one member of a shared panel.
    const pick = send === "test" ? [mails[0], mails.find((m) => m.shared)].filter((m, i, a) => m && a.indexOf(m) === i) : mails;
    const r = send === "test" ? await sendTest(token, pick, "conference schedule mail")
      : await sendOnce(env, token, sentKey, pick, "conference schedule mail");
    return json({ ok: r.left === 0, date: schedule.date, send,
      teachers: mails.length, ...r, booked: mails.map((m) => m.booked), without_email: missing.length }, 200, {});
  }
  if (body.action === "fix_totals") { // the special-price list, then the same Total formula in every Orders row
    const token = await accessToken(env);
    if (!token) return json({ ok: false, error: "not connected" }, 503, {});
    const call = workbook(token, env);
    const weeks = await refreshMenus(call, env);
    return json({ ok: true, menu_weeks: weeks, rows: await fixTotals(call) }, 200, {});
  }
  if (body.action === "conference_reminders") { // the morning-of reminders: "test" (one sample to test_to) or "now" (once)
    const send = String(body.send || ""), to = String(body.test_to || "").trim();
    if (!["test", "now"].includes(send)) return json({ ok: false, error: "send must be test or now" }, 400, {});
    if (send === "test" && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(to)) return json({ ok: false, error: "test_to is required for a test" }, 400, {});
    const schedule = await loadJson(env.CONF_URL);
    return json(await conferenceReminders(env, schedule, send === "test" ? to : ""), 200, {});
  }
  if (body.action === "conference_allow_late") { // opens one teacher's time for one booking after sign-up closed (a call-in)
    const schedule = await loadJson(env.CONF_URL);
    const teacher = (schedule && schedule.teachers || []).find((t) => normName(t.name) === normName(body.teacher));
    const slot = teacher && teacherSlots(schedule, teacher).find((x) => normTime(x.label) === normTime(body.time));
    if (!teacher || !slot) return json({ ok: false, error: "no such teacher or time on the schedule" }, 400, {});
    // No names here: the family's details go straight to the booking form, never through a (public) workflow log.
    await env.LUNCH_KV.put(lateKey(schedule, teacher.id, slot.id), "1", { expirationTtl: 1800 });
    return json({ ok: true, teacher: teacher.name, time: slot.label, open_minutes: 30 }, 200, {});
  }
  if (body.action === "conference_schedule_one") { // one teacher's list again (e.g. after a late booking), marked final once closed
    const schedule = await loadJson(env.CONF_URL);
    const token = await accessToken(env);
    if (!token) return json({ ok: false, error: "not connected" }, 503, {});
    const call = workbook(token, env);
    const { mails } = scheduleMails(schedule, (await readBookingDetails(call)) || [], await readTeachers(call), env);
    const m = mails.find((x) => normName(x.name) === normName(body.teacher));
    if (!m) return json({ ok: false, error: "no such teacher, or no email on the Teachers tab" }, 400, {});
    const r = await graph(token, "POST", "/me/sendMail", m.mail);
    return json({ ok: r.ok, booked: m.booked }, r.ok ? 200 : 502, {});
  }
  if (body.action === "homerooms_late") { // this week's lists to the teachers, when the Monday 7 AM run didn't send them
    const week = String(body.week || ""), now = new Date();
    const monday = new Date(now.getTime() - ((now.getUTCDay() + 6) % 7) * 86400000).toISOString().slice(0, 10);
    if (week !== monday) return json({ ok: false, error: `only this week (${monday}) can be sent late` }, 400, {});
    return json(await homeroomRun(env, week), 200, {});
  }
  if (body.action === "homerooms") {
    const week = String(body.week || ""), to = String(body.test_to || "").trim();
    if (!/^\d{4}-\d{2}-\d{2}$/.test(week) || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(to)) {
      return json({ ok: false, error: "week (YYYY-MM-DD) and test_to are required" }, 400, {});
    }
    return json(await homeroomRun(env, week, to), 200, {});
  }
  return json({ ok: false, error: "Unknown action" }, 400, {});
}

// Removes every row of one lunch order, by order number, only if each of its rows has a Student or
// Parent starting with "TEST" (admin upkeep). Bottom row first, so the row numbers stay right.
export async function deleteTestOrder(call, table, id) {
  const r = await call("GET", `/tables/${encodeURIComponent(table)}/range?$select=text`);
  if (!r.ok) return { deleted: 0, error: `table ${r.status}` };
  const [head, ...rows] = (await r.json()).text || [];
  const col = Object.fromEntries((head || []).map((h, i) => [String(h).trim(), i]));
  const hits = rows.map((row, i) => [row, i]).filter(([row]) => String(row[col["Order #"]] || "").trim() === id);
  if (!hits.length) return { deleted: 0, error: "no order with that number" };
  const test = (v) => /^TEST/i.test(String(v || "").trim());
  if (!hits.every(([row]) => test(row[col.Student]) || test(row[col.Parent]))) return { deleted: 0, error: "not a TEST order" };
  let deleted = 0;
  for (const [, i] of hits.reverse()) {
    let d = await call("DELETE", `/tables/${encodeURIComponent(table)}/rows/itemAt(index=${i})`);
    if (!d.ok) d = await call("DELETE", `/tables/${encodeURIComponent(table)}/rows/${i}`);
    if (!d.ok) return { deleted, error: `delete ${d.status}` };
    deleted++;
  }
  return { deleted };
}

// ------------------------------------------------------------------ orders
async function order(request, env, cors) {
  if (!cors["Access-Control-Allow-Origin"]) return json({ ok: false, error: "Not allowed" }, 403, cors);
  const text = await request.text();
  if (text.length > 20000) return json({ ok: false, error: "Order is too large" }, 413, cors);
  let body;
  try { body = JSON.parse(text) || {}; } catch { return json({ ok: false, error: "Bad request" }, 400, cors); }
  if (body.website) return json({ ok: true, order_id: "0", total: 0, email_sent: true }, 200, cors); // spam trap

  const ip = request.headers.get("CF-Connecting-IP") || "unknown";
  if (await tooMany(env, ip)) {
    return json({ ok: false, error: "Too many orders from this connection; please call the office" }, 429, cors);
  }
  const menu = pickWeek(await loadMenu(env), body.week_start);
  const first = validateOrder(body, menu, Date.now());
  if (first.error) return json({ ok: false, error: first.error }, 400, cors);
  const token = await accessToken(env);
  if (!token) return json({ ok: false, error: "Online ordering isn't connected yet" }, 503, cors);
  // Staff families (Staff Families tab of the workbook) pay the staff price for every child.
  let staffFamily = false;
  try {
    const kids = Array.isArray(body.children) ? body.children.map((k) => k && k.name) : [];
    staffFamily = isStaffFamily(await readStaffFamilies(workbook(token, env)), { last: body.parent_last, email: body.email }, kids);
  } catch (err) { console.error("staff families", err); }
  const checked = validateOrder(body, menu, Date.now(), staffFamily);
  if (checked.error) return json({ ok: false, error: checked.error }, 400, cors);

  const orderId = newOrderId();

  const rows = orderRows(checked.order, menu, orderId, new Date());
  const add = await graph(token, "POST",
    `/me/drive/root:/${encodePath(env.WORKBOOK_PATH)}:/workbook/tables/${encodeURIComponent(env.TABLE || "Orders")}/rows/add`,
    { index: null, values: rows });
  if (!add.ok) {
    console.error("workbook", add.status, await add.text());
    return json({ ok: false, error: "We couldn't save your order" }, 502, cors);
  }
  const mail = await sendConfirmation(env, token, confirmationMail(checked.order, menu, orderId, env), "mail");
  const hidePrice = checked.order.staffPrice;
  return json({ ok: true, order_id: orderId, total: hidePrice ? null : checked.order.total, email_sent: mail }, 200, cors);
}

// menu.json lists every upcoming week under "weeks" (its top level is the first open week): the order is for
// the week the parent picked. An older menu.json without "weeks" is used as it is.
export function pickWeek(menu, weekStart) {
  if (!menu || !Array.isArray(menu.weeks) || !weekStart) return menu;
  const w = menu.weeks.find((x) => x.week_start === weekStart);
  return w ? { ...menu, ...w } : menu;
}

export function validateOrder(body, menu, now, staffFamily = false) {
  if (!menu || !menu.week_start || !menu.deadline || !menu.days || !menu.days.length) {
    return { error: "Online ordering isn't open right now" };
  }
  if (now > Date.parse(menu.deadline)) return { error: "Ordering for this week is closed; please call the office" };
  if (body.week_start && body.week_start !== menu.week_start) {
    return { error: "The menu changed; please reload the page and order again" };
  }
  const str = (v, max) => String(v == null ? "" : v).replace(/[\u0000-\u001f]/g, " ").trim().slice(0, max);
  const parent = {
    first: str(body.parent_first, 60), last: str(body.parent_last, 60),
    email: str(body.email, 120), phone: str(body.phone, 30),
  };
  if (!parent.first || !parent.last) return { error: "Please enter your first and last name" };
  if (!/^[^@\s<>"]+@[^@\s<>"]+\.[^@\s<>"]+$/.test(parent.email)) return { error: "Please enter a valid email address" };
  if (!parent.phone) return { error: "Please enter a phone number" };
  const kids = Array.isArray(body.children) ? body.children : [];
  if (!kids.length) return { error: "Please add a student" };
  if (kids.length > MAX_CHILDREN) return { error: "Too many students in one order" };
  const open = new Map(menu.days.map((d) => [d.key, d]));
  const grades = new Map(menu.grades.map((g) => [g.value, g]));
  const children = [];
  let total = 0;
  for (const k of kids) {
    const name = str(k && k.name, 80);
    const grade = grades.get(str(k && k.grade, 10));
    const days = [...new Set(Array.isArray(k && k.days) ? k.days.map((d) => str(d, 3)) : [])];
    if (!name) return { error: "Please enter each student's name" };
    if (!grade) return { error: `Please choose a grade for ${name}` };
    if (!days.length) return { error: `Please choose at least one day for ${name}` };
    if (days.some((d) => !open.has(d))) return { error: "That day isn't on this week's menu; please reload the page" };
    // A day with choices (e.g. Cheese pizza or Pepperoni pizza) needs one of them, exactly as on the menu.
    const picked = (k && typeof k.choices === "object" && k.choices) || {};
    const choices = {};
    for (const d of days) {
      const opts = open.get(d).options || [];
      if (!opts.length) continue;
      const want = str(picked[d], 60).toLowerCase();
      const hit = opts.find((o) => o.toLowerCase() === want);
      if (!hit) return { error: `Please choose ${open.get(d).day}'s lunch for ${name}` };
      choices[d] = hit;
    }
    const kind = grade.staff || staffFamily ? "staff" : grade.preschool ? "preschool" : "regular";
    const price = menu.prices[kind];
    if (!(price > 0)) return { error: `Please choose a grade for ${name}` };
    const ordered = DAY_KEYS.filter((d) => days.includes(d));
    // A day with its own prices (a special meal, e.g. Thanksgiving) costs that instead of the usual price.
    const dayPrices = Object.fromEntries(ordered.map((d) => [d, (open.get(d).prices && open.get(d).prices[kind]) || price]));
    total += ordered.reduce((n, d) => n + dayPrices[d], 0);
    children.push({ name, grade, price, days: ordered, choices, dayPrices });
  }
  // Staff prices aren't shown on the website (Garrett): staff and staff-family orders get no total there,
  // but their confirmation email has it.
  const staffPrice = staffFamily || children.some((c) => c.grade.staff);
  return { order: { parent, children, total: Math.round(total * 100) / 100, staffFamily, staffPrice } };
}

export function orderRows(order, menu, orderId, now) {
  const parent = `${order.parent.first} ${order.parent.last}`;
  return order.children.map((c) => [
    eastern(now, true), usDate(menu.week_start), orderId, text(parent), text(order.parent.email), text(order.parent.phone),
    text(c.name), c.grade.label, c.grade.preschool ? "Yes" : "No", c.price,
    ...DAY_KEYS.map((d) => (c.days.includes(d) ? text((c.choices && c.choices[d]) || "X") : "")),
    '=COUNTIF(Orders[@[Mon]:[Fri]],"?*")', TOTAL_FORMULA,
    [order.staffFamily && !c.grade.staff ? "Staff family price" : "", ...specialNotes(c, menu)].filter(Boolean).join("; "),
  ]);
}

// Days at a special price: the Total formula (the same in every row, see TOTAL_FORMULA) adds the extra from the
// special-price list on the Homerooms tab; Notes says so.
const DAY_COLS = { mon: "Mon", tue: "Tue", wed: "Wed", thu: "Thu", fri: "Fri" };
function specialDays(c) {
  return (c.days || []).filter((d) => c.dayPrices && Math.abs(c.dayPrices[d] - c.price) > 0.001);
}
function specialNotes(c, menu) {
  const byKey = new Map((menu.days || []).map((x) => [x.key, x]));
  return specialDays(c).map((d) => `${(byKey.get(d) || {}).day || DAY_COLS[d]} ${money(c.dayPrices[d])} (special price)`);
}

export function confirmationMail(order, menu, orderId, env) {
  const e = escapeHtml;
  const byKey = new Map(menu.days.map((d) => [d.key, d]));
  const kids = order.children.map((c) => {
    const lines = c.days.map((d) => {
      const day = byKey.get(d);
      const each = c.dayPrices ? c.dayPrices[d] : c.price;
      const special = Math.abs(each - c.price) > 0.001 ? ` (${money(each)})` : "";
      return `<li>${e(day.day)} ${e(day.date_label)}: ${e((c.choices && c.choices[d]) || day.meal)}${special}</li>`;
    }).join("");
    const count = `${c.days.length} lunch${c.days.length === 1 ? "" : "es"}`;
    const sub = c.days.reduce((n, d) => n + (c.dayPrices ? c.dayPrices[d] : c.price), 0);
    const at = c.days.every((d) => !c.dayPrices || Math.abs(c.dayPrices[d] - c.price) < 0.001) ? ` at ${money(c.price)}` : "";
    return `<p style="margin:12px 0 4px"><b>${e(c.name)}</b> (${e(c.grade.label)}), ${count}` +
      `${at}: ${money(sub)}</p><ul style="margin:0">${lines}</ul>`;
  }).join("");
  const content =
    `<p>Dear ${e(order.parent.first)} ${e(order.parent.last)},</p>` +
    `<p>Thank you for your hot lunch order for the week of ${e(menu.week_label)}. Here is what we received:</p>` +
    kids +
    // The email always has the prices and total, staff orders too (Garrett); only the website hides staff prices.
    `<p style="margin-top:14px"><b>Total: ${money(order.total)}</b> (order number ${e(orderId)})</p>` +
    `<p>Lunch charges are added to your Gradelink account. To change or cancel this order, please call the ` +
    `school office at (301) 856-1616 or reply to this email.</p>` +
    `<p>Gratefully,<br>${e(env.SIGNATURE || "Independent Baptist Academy").replace(/\n/g, "<br>")}</p>`;
  const message = {
    subject: `Hot lunch order received: week of ${menu.week_label}`,
    body: { contentType: "HTML", content },
    toRecipients: [{ emailAddress: { address: order.parent.email, name: `${order.parent.first} ${order.parent.last}` } }],
  };
  if (env.REPLY_TO) message.replyTo = [{ emailAddress: { address: env.REPLY_TO } }];
  return { message, saveToSentItems: true };
}

// ------------------------------------------------------------------ conferences
async function conferences(env, cors) {
  if (!cors["Access-Control-Allow-Origin"]) return json({ ok: false, error: "Not allowed" }, 403, cors);
  const schedule = await loadJson(env.CONF_URL);
  const token = await accessToken(env);
  if (!token) return json({ ok: false, error: "Online sign-up isn't connected yet" }, 503, cors);
  const bookings = await bookingsOrTab(workbook(token, env));
  return json({ ok: true, date: schedule.date, taken: takenSlots(schedule, bookings) }, 200, cors);
}

async function conference(request, env, cors) {
  if (!cors["Access-Control-Allow-Origin"]) return json({ ok: false, error: "Not allowed" }, 403, cors);
  const text = await request.text();
  if (text.length > 5000) return json({ ok: false, error: "Too large" }, 413, cors);
  let body;
  try { body = JSON.parse(text) || {}; } catch { return json({ ok: false, error: "Bad request" }, 400, cors); }
  if (body.website) return json({ ok: true, booking_id: "0", time: "", email_sent: true }, 200, cors); // spam trap

  const ip = request.headers.get("CF-Connecting-IP") || "unknown";
  if (await tooMany(env, ip, "rlc")) {
    return json({ ok: false, error: "Too many sign-ups from this connection; please call the office" }, 429, cors);
  }
  const schedule = await loadJson(env.CONF_URL);
  let checked = validateBooking(body, schedule, Date.now());
  // After sign-up closes, a time the office opened for one late booking (admin "conference_allow_late") still takes it.
  const late = schedule && schedule.date ? lateKey(schedule, String(body.teacher || ""), String(body.slot || "")) : "";
  const lateOk = checked.error && late && await env.LUNCH_KV.get(late);
  if (lateOk) checked = validateBooking(body, schedule, Date.parse(schedule.deadline) - 1);
  if (checked.error) return json({ ok: false, error: checked.error }, 400, cors);
  const b = checked.booking;
  const token = await accessToken(env);
  if (!token) return json({ ok: false, error: "Online sign-up isn't connected yet" }, 503, cors);

  // Two parents tapping the same time at once: the first one holds it for a minute while it is saved.
  const lock = `conf-lock:${schedule.date}:${b.teacher.id}:${b.slot.id}`;
  const taken = { ok: false, code: "taken", error: `Someone just booked ${b.slot.label} with ${b.teacher.name}. Please pick another time.` };
  if (await env.LUNCH_KV.get(lock)) return json(taken, 409, cors);
  await env.LUNCH_KV.put(lock, "1", { expirationTtl: 60 });

  const call = workbook(token, env);
  const clash = conflict(b, schedule, await bookingsOrTab(call));
  if (clash) {
    if (clash.code !== "taken") await env.LUNCH_KV.delete(lock);
    return json({ ok: false, ...clash }, clash.code === "taken" ? 409 : 400, cors);
  }
  const id = newOrderId();
  const add = await call("POST", `/tables/${CONF_TABLE}/rows/add`,
    { index: null, values: [bookingRow(b, schedule, id, eastern(new Date(), true))] });
  if (!add.ok) {
    console.error("conference workbook", add.status, await add.text());
    await env.LUNCH_KV.delete(lock);
    return json({ ok: false, error: "We couldn't save your booking" }, 502, cors);
  }
  if (lateOk) await env.LUNCH_KV.delete(late);
  const mail = await sendConfirmation(env, token, parentMail(b, schedule, id, env), "conference mail");
  try {
    // Every teacher in the panel (all three for High School) whose email is on the Teachers tab.
    const teachers = await readTeachers(call);
    for (const name of b.teacher.members && b.teacher.members.length ? b.teacher.members : [b.teacher.name]) {
      const to = teacherEmail(teachers, name);
      if (!to) continue;
      await sendMail(token, teacherMail(b, schedule, id, to, name, env), "teacher mail");
    }
  } catch (err) { console.error("teacher mail", err && err.message); }
  return json({ ok: true, booking_id: id, time: b.slot.label, email_sent: mail }, 200, cors);
}

function lateKey(schedule, teacherId, slotId) { return `conf-late:${schedule.date}:${teacherId}:${slotId}`; }

// The bookings, adding the Conferences tab first if the workbook doesn't have it yet.
async function bookingsOrTab(call) {
  const rows = await readBookings(call);
  if (rows) return rows;
  await ensureConferenceTab(call);
  return [];
}

// ------------------------------------------------------------------ school tours
async function tours(env, cors) {
  if (!cors["Access-Control-Allow-Origin"]) return json({ ok: false, error: "Not allowed" }, 403, cors);
  // The counts are kept for a minute (KV), so most visitors don't wait for Microsoft sign-in and the
  // workbook read (2-5 seconds). A sign-up clears them; an office edit in the workbook shows within a minute.
  // Every sign-up is checked against the workbook itself, so a count a minute old can't overbook a tour.
  const kept = await env.LUNCH_KV.get(TOURS_TAKEN, "json");
  if (kept) return json({ ok: true, taken: kept }, 200, cors);
  const schedule = await loadJson(env.TOUR_URL);
  const token = await accessToken(env);
  if (!token) return json({ ok: false, error: "Online sign-up isn't connected yet" }, 503, cors);
  const taken = takenCounts(schedule, await signupsOrTab(workbook(token, env)));
  await env.LUNCH_KV.put(TOURS_TAKEN, JSON.stringify(taken), { expirationTtl: 60 });
  return json({ ok: true, taken }, 200, cors);
}

const TOURS_TAKEN = "tours-taken";

async function tour(request, env, cors, ctx) {
  if (!cors["Access-Control-Allow-Origin"]) return json({ ok: false, error: "Not allowed" }, 403, cors);
  const text = await request.text();
  if (text.length > 5000) return json({ ok: false, error: "Too large" }, 413, cors);
  let body;
  try { body = JSON.parse(text) || {}; } catch { return json({ ok: false, error: "Bad request" }, 400, cors); }
  if (body.website) return json({ ok: true, signup_id: "0", email_sent: true }, 200, cors); // spam trap

  const ip = request.headers.get("CF-Connecting-IP") || "unknown";
  if (await tooMany(env, ip, "rlt")) {
    return json({ ok: false, error: "Too many sign-ups from this connection; please call the office" }, 429, cors);
  }
  const schedule = await loadJson(env.TOUR_URL);
  const checked = validateSignup(body, schedule, Date.now());
  if (checked.error) return json({ ok: false, error: checked.error }, 400, cors);
  const s = checked.signup;
  const token = await accessToken(env);
  if (!token) return json({ ok: false, error: "Online sign-up isn't connected yet" }, 503, cors);

  // One sign-up at a time per tour, so the last spot can't go to two families.
  const lock = `tour-lock:${s.tour.id}`;
  if (await env.LUNCH_KV.get(lock)) {
    return json({ ok: false, code: "busy", error: "Another family is signing up for this tour right now. Please try again in a minute." }, 409, cors);
  }
  await env.LUNCH_KV.put(lock, "1", { expirationTtl: 60 });
  try {
    const call = workbook(token, env);
    const signups = await signupsOrTab(call);
    const clash = tourConflict(s, signups);
    if (clash) {
      if (clash.code === "full") await env.LUNCH_KV.delete(TOURS_TAKEN); // the page reloads the counts next
      return json({ ok: false, ...clash }, clash.code === "full" ? 409 : 400, cors);
    }
    const id = newOrderId();
    // A table made before the Address / Heard about IBA columns gets them now, so nothing the family typed is lost.
    let head = signups.head || [];
    const missing = TOUR_COLUMNS.filter((c) => !head.includes(c));
    if (head.length && missing.length && await addTourColumns(call, head) === missing.length) head = head.concat(missing);
    const submitted = eastern(new Date(), true);
    const row = signupRow(s, id, submitted, head);
    const add = await call("POST", `/tables/${TOUR_TABLE}/rows/add`, { index: null, values: [row] });
    if (!add.ok) {
      console.error("tour workbook", add.status, await add.text());
      return json({ ok: false, error: "We couldn't save your sign-up" }, 502, cors);
    }
    await env.LUNCH_KV.delete(TOURS_TAKEN);
    const count = takenCounts(schedule, signups)[s.tour.id] + 1 || 1;
    const mail = await sendConfirmation(env, token, familyMail(s, id, env), "tour mail");
    if (env.TOUR_NOTIFY) {
      await sendMail(token, officeMail(s, id, count, env), "tour office mail");
    }
    await later(ctx, addToMonday(env, "tour", signupRow(s, id, submitted)));
    return json({ ok: true, signup_id: id, email_sent: mail }, 200, cors);
  } finally {
    await env.LUNCH_KV.delete(lock);
  }
}

// The sign-ups, adding the Tours tab first if the workbook doesn't have it yet.
async function signupsOrTab(call) {
  const rows = await readSignups(call);
  if (rows) return rows;
  await ensureTourTab(call);
  return [];
}

// ------------------------------------------------------------------ Request Info inquiries
async function inquiry(request, env, cors, ctx) {
  if (!cors["Access-Control-Allow-Origin"]) return json({ ok: false, error: "Not allowed" }, 403, cors);
  const text = await request.text();
  if (text.length > 6000) return json({ ok: false, error: "Too large" }, 413, cors);
  let body;
  try { body = JSON.parse(text) || {}; } catch { return json({ ok: false, error: "Bad request" }, 400, cors); }
  if (body.website) return json({ ok: true, request_id: "0", email_sent: true }, 200, cors); // spam trap

  const ip = request.headers.get("CF-Connecting-IP") || "unknown";
  if (await tooMany(env, ip, "rlin")) {
    return json({ ok: false, error: "Too many requests from this connection; please call the office" }, 429, cors);
  }
  const checked = validateInquiry(body, Date.now());
  if (checked.error) return json({ ok: false, error: checked.error }, 400, cors);
  const q = checked.inquiry;
  const token = await accessToken(env);
  if (!token) return json({ ok: false, error: "Online requests aren't connected yet" }, 503, cors);

  const call = workbook(token, env);
  const id = newOrderId();
  const row = { index: null, values: [inquiryRow(q, id, eastern(new Date(), true))] };
  let add = await call("POST", `/tables/${INQUIRY_TABLE}/rows/add`, row);
  if (add.status === 404 && await ensureInquiryTab(call)) add = await call("POST", `/tables/${INQUIRY_TABLE}/rows/add`, row);
  if (!add.ok) {
    console.error("inquiry workbook", add.status, await add.text());
    return json({ ok: false, error: "We couldn't save your request" }, 502, cors);
  }
  const mail = await sendConfirmation(env, token, inquiryFamilyMail(q, id, env), "inquiry mail");
  if (env.INQUIRY_NOTIFY) {
    await sendMail(token, inquiryOfficeMail(q, id, env), "inquiry office mail");
  }
  await later(ctx, addToMonday(env, "inquiry", row.values[0]));
  return json({ ok: true, request_id: id, email_sent: mail }, 200, cors);
}

// ------------------------------------------------------------------ Report Student Absence
async function absence(request, env, cors) {
  if (!cors["Access-Control-Allow-Origin"]) return json({ ok: false, error: "Not allowed" }, 403, cors);
  const text = await request.text();
  if (text.length > 6000000) return json({ ok: false, error: "The document is too large (4 MB at most)" }, 413, cors);
  let body;
  try { body = JSON.parse(text) || {}; } catch { return json({ ok: false, error: "Bad request" }, 400, cors); }
  if (body.website) return json({ ok: true, absence_id: "0", email_sent: true }, 200, cors); // spam trap
  if (!body.document && text.length > 6000) return json({ ok: false, error: "Too large" }, 413, cors);

  const ip = request.headers.get("CF-Connecting-IP") || "unknown";
  if (await tooMany(env, ip, "rlab")) {
    return json({ ok: false, error: "Too many reports from this connection; please call the office" }, 429, cors);
  }
  const checked = validateAbsence(body, Date.now());
  if (checked.error) return json({ ok: false, error: checked.error }, 400, cors);
  const q = checked.absence;
  const docChecked = validateDocument(body.document);
  if (docChecked.error) return json({ ok: false, error: docChecked.error }, 400, cors);
  const doc = docChecked.doc;
  const token = await accessToken(env);
  if (!token) return json({ ok: false, error: "Online absence reports aren't connected yet" }, 503, cors);

  const call = workbook(token, env);
  let teacher = null;
  try { teacher = homeroomFor(await readTeachers(call), q.grade); } catch (err) { console.error("absence teachers", err); }
  const id = newOrderId();
  // The document goes to the office OneDrive first, so its link can go in the row.
  let link = "";
  if (doc) {
    try {
      const up = await fetch(`${GRAPH}/me/drive/root:/${encodePath(documentPath(q, id, doc))}:/content?@microsoft.graph.conflictBehavior=rename`,
        { method: "PUT", headers: { Authorization: `Bearer ${token}`, "Content-Type": doc.type }, body: doc.bytes });
      if (up.ok) link = String((await up.json()).webUrl || "");
      else console.error("absence document", up.status, await up.text());
    } catch (err) { console.error("absence document", err && err.message); }
  }
  const cell = doc ? documentCell(link || "Couldn't be saved; see the office email") : "";
  const row = { index: null, values: [absenceRow(q, id, eastern(new Date(), true), teacher, cell)] };
  let add = await call("POST", `/tables/${ABSENCE_TABLE}/rows/add`, row);
  if (add.status === 404 && await ensureAbsenceTab(call)) add = await call("POST", `/tables/${ABSENCE_TABLE}/rows/add`, row);
  else if (add.status === 400) {
    // Most likely the Document column is missing: add it, or else save the row without the link (the office email has it).
    if (await addAbsenceColumns(call)) add = await call("POST", `/tables/${ABSENCE_TABLE}/rows/add`, row);
    if (!add.ok) add = await call("POST", `/tables/${ABSENCE_TABLE}/rows/add`, { index: null, values: [row.values[0].slice(0, -1)] });
  }
  if (!add.ok) {
    console.error("absence workbook", add.status, await add.text());
    return json({ ok: false, error: "We couldn't save your report" }, 502, cors);
  }
  const mail = await sendConfirmation(env, token, absenceParentMail(q, id, env, doc, teacher), "absence mail");
  if (env.ABSENCE_NOTIFY) {
    await sendMail(token, absenceOfficeMail(q, id, env, teacher, doc, link), "absence office mail");
  }
  if (doc && teacher) {
    await sendMail(token, absenceTeacherMail(q, id, env, teacher), "absence teacher mail");
  }
  return json({ ok: true, absence_id: id, email_sent: mail, teacher_told: Boolean(teacher), document_saved: doc ? Boolean(link) : undefined }, 200, cors);
}

// ------------------------------------------------------------------ Feedback for Administration
async function feedback(request, env, cors) {
  if (!cors["Access-Control-Allow-Origin"]) return json({ ok: false, error: "Not allowed" }, 403, cors);
  const text = await request.text();
  if (text.length > 8000) return json({ ok: false, error: "Too large" }, 413, cors);
  let body;
  try { body = JSON.parse(text) || {}; } catch { return json({ ok: false, error: "Bad request" }, 400, cors); }
  if (body.website) return json({ ok: true, feedback_id: "0" }, 200, cors); // spam trap

  const ip = request.headers.get("CF-Connecting-IP") || "unknown";
  if (await tooMany(env, ip, "rlfb")) {
    return json({ ok: false, error: "Too many responses from this connection; please try again later" }, 429, cors);
  }
  const checked = validateFeedback(body);
  if (checked.error) return json({ ok: false, error: checked.error }, 400, cors);
  const token = await accessToken(env);
  if (!token) return json({ ok: false, error: "Online feedback isn't connected yet" }, 503, cors);

  const call = workbook(token, env);
  const id = newOrderId();
  const row = { index: null, values: [feedbackRow(checked.feedback, id, eastern(new Date(), true))] };
  let add = await call("POST", `/tables/${FEEDBACK_TABLE}/rows/add`, row);
  if (add.status === 404 && await ensureFeedbackTab(call)) add = await call("POST", `/tables/${FEEDBACK_TABLE}/rows/add`, row);
  if (!add.ok) {
    console.error("feedback workbook", add.status, await add.text());
    return json({ ok: false, error: "We couldn't save your feedback" }, 502, cors);
  }
  return json({ ok: true, feedback_id: id }, 200, cors);
}

// ------------------------------------------------------------------ forms the office adds (src/forms.js)
// forms(): the published forms the response is checked against (The Kings Corner's, or the Teacher Portal's).
async function formResponse(request, env, cors, forms, ctx, staff = false) {
  if (!cors["Access-Control-Allow-Origin"]) return json({ ok: false, error: "Not allowed" }, 403, cors);
  const text = await request.text();
  if (text.length > 200000) return json({ ok: false, error: "Too large" }, 413, cors);
  let body;
  try { body = JSON.parse(text) || {}; } catch { return json({ ok: false, error: "Bad request" }, 400, cors); }
  if (body.website) return json({ ok: true, response_id: "0", email_sent: true }, 200, cors); // spam trap

  const ip = request.headers.get("CF-Connecting-IP") || "unknown";
  // Signed-in teachers all send from the school's one connection, so they get their own, much higher limit.
  if (await (staff ? tooMany(env, ip, "rltf", 200) : tooMany(env, ip, "rlcf"))) {
    return json({ ok: false, error: "Too many responses from this connection; please try again later" }, 429, cors);
  }
  const checked = validateResponse(body, await forms(), Date.now());
  if (checked.error) return json({ ok: false, error: checked.error }, 400, cors);
  const { form, entry } = checked;
  const token = await accessToken(env);
  if (!token) return json({ ok: false, error: "Online forms aren't connected yet" }, 503, cors);

  const id = newOrderId();
  // A meeting time only one person can have (forms.js bookSlot): checked and booked under a short lock.
  const slot = form.slot_table ? slotAnswer(form, entry) : "";
  let lock = "";
  if (slot) {
    lock = `slot-lock:${form.slot_table}:${slot.toLowerCase()}`;
    const takenNow = { ok: false, taken: true, error: "Someone just picked that meeting time; please choose another" };
    if (await env.LUNCH_KV.get(lock)) return json(takenNow, 409, cors);
    await env.LUNCH_KV.put(lock, "1", { expirationTtl: 60 });
    const call = workbook(token, env), rows = await readSlots(call, form);
    if (!rows) { await env.LUNCH_KV.delete(lock); return json({ ok: false, error: "We couldn't check the meeting times; please try again" }, 502, cors); }
    if (slotTaken(rows, slot, entry.email)) { await env.LUNCH_KV.delete(lock); return json(takenNow, 409, cors); }
    const booked = await bookSlot(call, form, entry, id, eastern(new Date(), true), rows);
    await env.LUNCH_KV.delete(lock);
    if (!booked) return json({ ok: false, error: "We couldn't save your meeting time; please try again" }, 502, cors);
  }
  // A private Teacher Portal form (teachers.py routing: staff self-evaluations) is emailed only, never saved.
  const saved = form.private ? { ok: true, sheet: null } :
    await saveResponse(workbook(token, env), env.LUNCH_KV, form, responseRow(entry, id, eastern(new Date(), true)), env);
  if (!saved.ok) {
    console.error("form workbook", form.id, saved.status);
    return json({ ok: false, error: "We couldn't save your response" }, 502, cors);
  }
  const where = { table: saved.table, sheet: saved.sheet };
  if (!form.private) await env.LUNCH_KV.put(`formresp:${id}`, JSON.stringify(where), { expirationTtl: 60 * 86400 });
  if (form.private) {
    // the notice is the only copy, so it must go out (the confirmation is a courtesy)
    const approvals = approvalsFor(form, entry);
    if (!noticeRecipients(form, env, approvals).length ||
      !(await sendMail(token, formNotice(form, entry, id, env, null, approvals), "private form notice"))) {
      return json({ ok: false, error: "We couldn't send your response; please try again" }, 502, cors);
    }
    const m = await sendConfirmation(env, token, formMail(form, entry, id, env), "form mail");
    return json({ ok: true, response_id: id, email_sent: m }, 200, cors);
  }
  const mail = await sendConfirmation(env, token, formMail(form, entry, id, env), "form mail");
  // A Teacher Portal form may have its own recipients and approvers (src/forms.js approvalsFor).
  const approvals = approvalsFor(form, entry);
  if (noticeRecipients(form, env, approvals).length) {
    await sendMail(token, formNotice(form, entry, id, env, saved.sheet, approvals), "form notice");
  }
  for (const a of form.one_email ? [] : approvals.filter((x) => x.needed)) {
    await sendMail(token, approvalMail(form, entry, id, a, form.approval_reply || env.REPLY_TO), "form approval");
  }
  if (form.monday) {
    // after the answer, like the other Monday copies; the item id is kept so a TEST clean-up removes it too
    await later(ctx, addFormToMonday(env, form, entry, id, eastern(new Date(), true), approvals).then((item) => item &&
      env.LUNCH_KV.put(`formresp:${id}`, JSON.stringify({ ...where, monday: item }), { expirationTtl: 60 * 86400 })));
  }
  return json({ ok: true, response_id: id, email_sent: mail }, 200, cors);
}

// GET /teachers/slots?form=<id>: the meeting times already booked on that form's tab (times only, no names).
async function formTakenSlots(env, cors, forms, id) {
  const form = (forms || []).find((f) => f && f.id === id && f.slot_table);
  if (!form) return json({ ok: true, taken: [] }, 200, cors);
  const token = await accessToken(env);
  if (!token) return json({ ok: false, error: "Online forms aren't connected yet" }, 503, cors);
  const rows = await readSlots(workbook(token, env), form);
  if (!rows) return json({ ok: false, error: "We couldn't read the meeting times" }, 502, cors);
  return json({ ok: true, taken: [...new Set(rows.map((x) => x.slot))] }, 200, cors);
}

// ------------------------------------------------------------------ transcript requests
function transcripts(env, cors) {
  if (!cors["Access-Control-Allow-Origin"]) return json({ ok: false, error: "Not allowed" }, 403, cors);
  return json({ ok: true, ...transcriptSettings(env) }, 200, cors);
}

const PAID_SAVING = "saving";
const PAID_UNSAVED = "Your payment went through, but we couldn't save your request. Please try again (you won't be charged twice) or call the office at (301) 856-1616.";
async function transcript(request, env, cors, ctx) {
  if (!cors["Access-Control-Allow-Origin"]) return json({ ok: false, error: "Not allowed" }, 403, cors);
  const text = await request.text();
  if (text.length > 8000) return json({ ok: false, error: "Too large" }, 413, cors);
  let body;
  try { body = JSON.parse(text) || {}; } catch { return json({ ok: false, error: "Bad request" }, 400, cors); }
  if (body.website) return json({ ok: true, request_id: "0", email_sent: true }, 200, cors); // spam trap

  const ip = request.headers.get("CF-Connecting-IP") || "unknown";
  if (await tooMany(env, ip, "rltr")) {
    return json({ ok: false, error: "Too many requests from this connection; please call the office" }, 429, cors);
  }
  const checked = validateRequest(body, Date.now());
  if (checked.error) return json({ ok: false, error: checked.error }, 400, cors);
  const q = checked.request;

  // Alumni who pay by card: the request is saved only once North says the payment went through.
  let paid = null, paidKey = "";
  if (needsCard(q, env)) {
    const p = await checkPayment(env, body.pay_token);
    if (p.error) {
      console.error("transcript payment check", p.error);
      return json({ ok: false, error: "We couldn't confirm your payment. Please try again or call the office." }, 402, cors);
    }
    if (!p.paid) return json({ ok: false, error: "Your payment didn't go through. Please check the card details and try again." }, 402, cors);
    if (!(Math.abs(p.amount - cardAmount(env)) < 0.005)) {
      console.error("transcript payment amount", p.amount);
      return json({ ok: false, error: "Your payment amount didn't match. Please call the office." }, 402, cors);
    }
    paid = p;
    paidKey = `trpaid:${p.guid || String(body.pay_token).slice(-40)}`;
    const done = await env.LUNCH_KV.get(paidKey); // the same payment never makes two requests
    if (done === PAID_SAVING) {
      return json({ ok: false, error: "Your payment went through and your request is still being saved. Please wait a minute, then try again." }, 409, cors);
    }
    if (done) return json({ ok: true, request_id: done, email_sent: true, paid: true, ...transcriptSettings(env) }, 200, cors);
  }

  const token = await accessToken(env);
  if (!token) {
    if (paid) console.error("transcript PAID but not connected", paid.guid);
    return json({ ok: false, error: paid ? PAID_UNSAVED
      : "Online requests aren't connected yet" }, 503, cors);
  }

  const call = workbook(token, env);
  const id = newOrderId();
  // Marked "saving" first and with its number only once the workbook or the office has it, so a paid request that
  // fails part way can be sent again with the same payment.
  if (paidKey) await env.LUNCH_KV.put(paidKey, PAID_SAVING, { expirationTtl: 60 });
  const row = { index: null, values: [requestRow(q, id, eastern(new Date(), true), env, paid)] };
  let add = null;
  try {
    add = await call("POST", `/tables/${TRANSCRIPT_TABLE}/rows/add`, row);
    if (add.status === 404 && await ensureTranscriptTab(call)) add = await call("POST", `/tables/${TRANSCRIPT_TABLE}/rows/add`, row);
  } catch (err) { console.error("transcript workbook", err && err.message); }
  let unsaved = false;
  if (!add || !add.ok) {
    if (add) console.error("transcript workbook", add.status, await add.text());
    // A paid request is never lost: the office gets every detail by email to add by hand.
    if (!paid) return json({ ok: false, error: "We couldn't save your request" }, 502, cors);
    unsaved = true;
  }
  const told = !!env.TRANSCRIPT_NOTIFY && await sendMail(token, transcriptOfficeMail(q, id, env, paid, unsaved), "transcript office mail");
  if (unsaved && !told) {
    console.error("transcript PAID but not saved", paid.guid);
    await env.LUNCH_KV.delete(paidKey);
    return json({ ok: false, error: PAID_UNSAVED }, 502, cors);
  }
  if (paidKey) await env.LUNCH_KV.put(paidKey, id, { expirationTtl: 60 * 60 * 24 * 90 });
  const mail = await sendConfirmation(env, token, requesterMail(q, id, env, paid), "transcript mail");
  if (!unsaved) await later(ctx, addToMonday(env, "transcript", row.values[0]));
  return json({ ok: true, request_id: id, email_sent: mail, paid: !!paid, ...transcriptSettings(env) }, 200, cors);
}

// Checks an alumni transcript request and opens a North card-payment session for its fee.
async function transcriptCheckout(request, env, cors) {
  if (!cors["Access-Control-Allow-Origin"]) return json({ ok: false, error: "Not allowed" }, 403, cors);
  const text = await request.text();
  if (text.length > 8000) return json({ ok: false, error: "Too large" }, 413, cors);
  let body;
  try { body = JSON.parse(text) || {}; } catch { return json({ ok: false, error: "Bad request" }, 400, cors); }
  if (body.website) return json({ ok: false, error: "Bad request" }, 400, cors);
  const ip = request.headers.get("CF-Connecting-IP") || "unknown";
  if (await tooMany(env, ip, "rltc")) {
    return json({ ok: false, error: "Too many requests from this connection; please call the office" }, 429, cors);
  }
  const checked = validateRequest(body, Date.now());
  if (checked.error) return json({ ok: false, error: checked.error }, 400, cors);
  if (!needsCard(checked.request, env)) return json({ ok: false, error: "No card payment is needed for this request" }, 400, cors);
  const s = await openCheckout(env);
  if (s.error) {
    console.error("transcript checkout", s.error);
    return json({ ok: false, error: "We couldn't open the payment form. Please try again or call the office." }, 502, cors);
  }
  return json({ ok: true, token: s.token, amount: cardAmount(env) }, 200, cors);
}

async function loadJson(url) {
  // As for the menu: the minute in the address skips GitHub's 5-minute cache.
  const r = await fetch(`${url}${url.includes("?") ? "&" : "?"}v=${Math.floor(Date.now() / 60000)}`, { cf: { cacheTtl: 30 } });
  if (!r.ok) throw new Error(`${url} ${r.status}`);
  return r.json();
}

async function loadMenu(env) {
  // The minute in the address skips GitHub's 5-minute cache, so a new menu counts within a minute.
  const url = `${env.MENU_URL}${env.MENU_URL.includes("?") ? "&" : "?"}v=${Math.floor(Date.now() / 60000)}`;
  const r = await fetch(url, { cf: { cacheTtl: 30 } });
  if (!r.ok) throw new Error(`menu ${r.status}`);
  return r.json();
}

// Sends from one connection, per clock hour: a slow, steady sender (the office on the phone) is never shut out.
async function tooMany(env, ip, prefix = "rl", max = 10) {
  const key = `${prefix}:${ip}:${Math.floor(Date.now() / 3600000)}`;
  const n = parseInt((await env.LUNCH_KV.get(key)) || "0", 10);
  if (n >= max) return true;
  await env.LUNCH_KV.put(key, String(n + 1), { expirationTtl: 3600 });
  return false;
}

// ------------------------------------------------------------------ Microsoft sign-in
let cached = { token: "", expires: 0 }; // access token for this Worker instance

function redirectUri(url) { return `${url.origin}/callback`; }

async function connect(url, env) {
  if (!env.SETUP_KEY || url.searchParams.get("key") !== env.SETUP_KEY) return page("Not allowed.", 403);
  const state = newOrderId() + newOrderId();
  await env.LUNCH_KV.put(`state:${state}`, "1", { expirationTtl: 600 });
  const auth = new URL(`https://login.microsoftonline.com/${env.TENANT_ID}/oauth2/v2.0/authorize`);
  auth.search = new URLSearchParams({
    client_id: env.CLIENT_ID, response_type: "code", redirect_uri: redirectUri(url),
    response_mode: "query", scope: SCOPES, state, login_hint: env.MAILBOX, prompt: "select_account",
  });
  return Response.redirect(auth.toString(), 302);
}

async function callback(url, env) {
  const state = url.searchParams.get("state") || "";
  if (!state || !(await env.LUNCH_KV.get(`state:${state}`))) return page("This sign-in link expired. Please start again.", 400);
  await env.LUNCH_KV.delete(`state:${state}`);
  const code = url.searchParams.get("code");
  if (!code) return page(`Microsoft sign-in didn't finish: ${escapeHtml(url.searchParams.get("error_description") || "no code")}`, 400);
  const tok = await tokenRequest(env, { grant_type: "authorization_code", code, redirect_uri: redirectUri(url) });
  if (!tok.access_token || !tok.refresh_token) return page("Microsoft sign-in failed. Please try again.", 400);
  const me = await (await graph(tok.access_token, "GET", "/me?$select=userPrincipalName,mail")).json();
  const who = String(me.userPrincipalName || me.mail || "").toLowerCase();
  if (who !== String(env.MAILBOX).toLowerCase()) {
    return page(`Signed in as ${escapeHtml(who)}, but online ordering must be connected with ${escapeHtml(env.MAILBOX)}. ` +
      "Please sign out of Microsoft and try again.", 403);
  }
  await env.LUNCH_KV.put("ms_refresh", tok.refresh_token);
  cached = { token: "", expires: 0 };
  return page(`Connected. Orders and sign-ups will be saved to ${escapeHtml(env.WORKBOOK_PATH)} and confirmations ` +
    `sent from ${escapeHtml(env.MAILBOX)}. You can close this page.`);
}

async function accessToken(env) {
  if (cached.token && Date.now() < cached.expires) return cached.token;
  const refresh = await env.LUNCH_KV.get("ms_refresh");
  if (!refresh) return "";
  const tok = await tokenRequest(env, { grant_type: "refresh_token", refresh_token: refresh, scope: SCOPES });
  if (!tok.access_token) {
    console.error("token refresh failed", tok.error, tok.error_description);
    return "";
  }
  if (tok.refresh_token && tok.refresh_token !== refresh) await env.LUNCH_KV.put("ms_refresh", tok.refresh_token);
  cached = { token: tok.access_token, expires: Date.now() + (Number(tok.expires_in || 3600) - 300) * 1000 };
  return cached.token;
}

async function tokenRequest(env, params) {
  const r = await fetch(`https://login.microsoftonline.com/${env.TENANT_ID}/oauth2/v2.0/token`, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({ client_id: env.CLIENT_ID, client_secret: env.CLIENT_SECRET, ...params }),
  });
  return r.json();
}

// Sends one email: true when Microsoft took it. It never throws, so a mail that fails after the row is saved can't
// make the page say the form failed (people would send it again).
async function sendMail(token, mail, label) {
  try {
    const r = await graph(token, "POST", "/me/sendMail", mail);
    if (r.ok) return true;
    console.error(label, r.status, await r.text());
  } catch (err) { console.error(label, err && err.message); }
  return false;
}

// The confirmation goes to whatever address was typed in, so one address gets at most CONFIRM_MAX a day (the school's
// own addresses: no limit, the office fills in forms for families). Past that the form is still saved.
const CONFIRM_MAX = 20;
async function sendConfirmation(env, token, mail, label) {
  const to = String(mail.message.toRecipients[0].emailAddress.address || "").trim().toLowerCase();
  if (!/@(ibcministries|ibaministries|ibaclinton)\.(org|com)$/.test(to)) {
    const key = `rlto:${await shortHash(to)}:${Math.floor(Date.now() / 86400000)}`;
    const n = parseInt((await env.LUNCH_KV.get(key)) || "0", 10);
    if (n >= CONFIRM_MAX) { console.error(label, "too many confirmations to one address today"); return false; }
    await env.LUNCH_KV.put(key, String(n + 1), { expirationTtl: 86400 });
  }
  return sendMail(token, mail, label);
}

async function shortHash(s) {
  const h = new Uint8Array(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(s)));
  return Array.from(h.slice(0, 8), (b) => b.toString(16).padStart(2, "0")).join("");
}

// A batch of real emails (homeroom lists, conference lists and reminders), each sent once. KV remembers which ones went
// out (a hash, no addresses), so a run that stops part way or has failures is finished by the next one without anyone
// getting two. At most SEND_MAX per run: Cloudflare allows 50 outside requests per run.
const SEND_MAX = 25;
async function sentState(env, key) {
  const v = await env.LUNCH_KV.get(key);
  if (!v || v === "0") return { done: false, ids: [] };
  if (!v.startsWith("{")) return { done: true, ids: [] }; // from before 2027: the number sent
  return JSON.parse(v);
}
async function sendOnce(env, token, key, mails, label) {
  const before = await sentState(env, key);
  if (before.done) return { sent: 0, left: 0, already_sent: true };
  const ids = new Set(before.ids), busy = `${key}:busy`;
  if (await env.LUNCH_KV.get(busy)) return { sent: 0, left: mails.length - ids.size, busy: true };
  await env.LUNCH_KV.put(busy, "1", { expirationTtl: 300 });
  let sent = 0, tried = 0, left = 0;
  try {
    for (const m of mails) {
      const id = await shortHash(`${m.mail.message.toRecipients[0].emailAddress.address}|${m.mail.message.subject}`);
      if (ids.has(id)) continue;
      if (tried < SEND_MAX && ++tried && await sendMail(token, m.mail, label)) { sent++; ids.add(id); } else left++;
    }
  } finally {
    if (ids.size) await env.LUNCH_KV.put(key, JSON.stringify({ done: left === 0, ids: [...ids] }), { expirationTtl: 60 * 86400 });
    await env.LUNCH_KV.delete(busy);
  }
  return { sent, left };
}
async function sendTest(token, mails, label) {
  let sent = 0;
  for (const m of mails) if (await sendMail(token, m.mail, label)) sent++;
  return { sent, left: mails.length - sent };
}

function graph(token, method, path, body) {
  return fetch(GRAPH + path, {
    method,
    headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
    body: body === undefined ? undefined : JSON.stringify(body),
  });
}

// ------------------------------------------------------------------ helpers
function corsHeaders(request, env) {
  const origin = request.headers.get("Origin") || "";
  const allowed = String(env.ALLOWED_ORIGINS || "").split(",").map((s) => s.trim()).filter(Boolean);
  const h = { "Access-Control-Allow-Methods": "GET, POST, OPTIONS", "Access-Control-Allow-Headers": "Content-Type, Authorization", Vary: "Origin" };
  if (allowed.includes(origin)) h["Access-Control-Allow-Origin"] = origin;
  return h;
}

// Work that can finish after the answer is sent (Monday copies); awaited when there is no ctx (tests).
async function later(ctx, promise) {
  if (ctx && ctx.waitUntil) ctx.waitUntil(promise); else await promise;
}

function json(data, status, headers) {
  return new Response(JSON.stringify(data), { status, headers: { ...headers, "Content-Type": "application/json" } });
}

function page(message, status = 200) {
  return new Response(`<!doctype html><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">` +
    `<title>Hot lunch ordering</title><body style="font:17px/1.5 system-ui,sans-serif;max-width:36em;margin:3em auto;padding:0 1em">` +
    `<h1 style="font-size:1.4em">Hot lunch ordering</h1><p>${message}</p></body>`,
  { status, headers: { "Content-Type": "text/html; charset=utf-8" } });
}

function newOrderId() {
  const a = new Uint8Array(5);
  crypto.getRandomValues(a);
  return Array.from(a, (b) => "ABCDEFGHJKLMNPQRSTUVWXYZ23456789"[b % 32]).join("");
}

function encodePath(p) { return String(p).split("/").map(encodeURIComponent).join("/"); }

export function escapeHtml(s) {
  return String(s).replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
}

function money(n) { return "$" + Number(n).toFixed(2); }

function usDate(iso) {
  const [y, m, d] = iso.split("-").map(Number);
  return `${m}/${d}/${y}`;
}

function eastern(date, withTime) {
  const parts = Object.fromEntries(new Intl.DateTimeFormat("en-US", {
    timeZone: "America/New_York", year: "numeric", month: "numeric", day: "numeric",
    hour: "numeric", minute: "2-digit", hour12: true,
  }).formatToParts(date).map((p) => [p.type, p.value]));
  const day = `${parts.month}/${parts.day}/${parts.year}`;
  return withTime ? `${day} ${parts.hour}:${parts.minute} ${parts.dayPeriod}` : day;
}
