// School tour sign-up (see tours.py and worker/). Tours, spots and deadlines come from
// tours/schedule.json and the sign-up counts from the sign-up service, which checks everything
// again, so nothing here is trusted.
(function () {
  var app = document.getElementById("tour-app");
  if (!app || !window.fetch) return;
  var api = app.getAttribute("data-api");
  var list = app.querySelector(".tour-list");
  var panel = document.getElementById("tour-panel");
  var schedule = null, taken = null, loadError = false, done = {}, open = null;
  // The tours come with the page (data-tours), so the Sign up buttons show at once; the open-spot counts
  // from the sign-up service fill in when they arrive (it can take a few seconds).
  try { schedule = JSON.parse(app.getAttribute("data-tours") || "null"); } catch (e) { schedule = null; }

  function esc(s) {
    return String(s == null ? "" : s).replace(/[&<>"']/g, function (c) {
      return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c];
    });
  }
  function left(t) { return Math.max(t.spots - ((taken && taken[t.id]) || 0), 0); }
  function closed(t) { return Date.now() > Date.parse(t.deadline); }

  function loadTaken() {
    return fetch(api + "/tours", { cache: "no-store" }).then(function (r) { return r.json(); }).then(function (d) {
      if (!d.ok) throw new Error(d.error || "unavailable");
      taken = d.taken || {}; loadError = false;
    }).catch(function () { loadError = true; });
  }

  // keepForm: leave a sign-up form that is already open as it is (counts arriving must not wipe what was typed).
  function render(message, keepForm) {
    var tours = schedule.tours.filter(function (t) { return Date.now() < Date.parse(t.starts); });
    if (!tours.length) {
      list.innerHTML = "";
      panel.innerHTML = '<p class="notice">No tours are scheduled right now. Please call the office at <a href="tel:3018561616">(301) 856-1616</a> to set up a visit.</p>';
      return;
    }
    list.innerHTML = tours.map(function (t) {
      var n = left(t), status, button = "";
      if (done[t.id]) status = '<span class="tour-status ok">You’re signed up</span>';
      else if (loadError) status = '<span class="tour-status">Open spots unknown</span>';
      else if (!taken && !closed(t)) {
        status = '<span class="tour-status">Checking open spots…</span>';
        button = '<button type="button" class="btn tour-pick" data-id="' + esc(t.id) + '">Sign up</button>';
      }
      else if (!n) status = '<span class="tour-status full">Full</span>';
      else if (closed(t)) status = '<span class="tour-status full">Sign-up closed</span>';
      else {
        status = '<span class="tour-status">' + n + " of " + t.spots + " spots open</span>";
        button = '<button type="button" class="btn tour-pick" data-id="' + esc(t.id) + '">Sign up</button>';
      }
      return '<li class="tour-card' + (open === t.id ? " open" : "") + '"><div><b>' + esc(t.label) + "</b>" +
        (t.note ? "<span>" + esc(t.note) + "</span>" : "") + status + "</div>" + button + "</li>";
    }).join("");
    var t = open && tours.filter(function (x) { return x.id === open; })[0];
    if (keepForm && t && document.getElementById("tour-form")) return;
    if (loadError) {
      panel.innerHTML = '<div class="notice err">We couldn’t load the open spots. Please reload the page in a minute, or call the office at <a href="tel:3018561616">(301) 856-1616</a>.</div>';
    } else if (t && done[t.id]) {
      panel.innerHTML = '<div class="notice ok" role="status"><b>You’re signed up</b> for the tour on ' + esc(t.label) +
        ". A confirmation email is on its way" + (done[t.id].email_sent ? "" : " (if it doesn’t arrive, please call the office)") +
        '. Please check in at the school office when you arrive. To change or cancel, call <a href="tel:3018561616">(301) 856-1616</a>.</div>';
    } else if (t) {
      panel.innerHTML = (message || "") + form(t);
      wire(t);
    } else {
      panel.innerHTML = message || "";
    }
  }

  var GRADES = ["K3", "K4", "K5", "1st", "2nd", "3rd", "4th", "5th", "6th", "7th", "8th", "9th", "10th", "11th", "12th"];
  var MAX_CHILDREN = 6;

  // One child's questions (what the office needs for Gradelink's Prospective Student Form).
  function child(n) {
    var p = "c" + n + "_";
    return '<fieldset class="tour-child" data-n="' + n + '"><legend>Child ' + n + "</legend>" +
      '<label>First name<input name="' + p + 'first" autocomplete="off" maxlength="60" required></label>' +
      '<label>Last name<input name="' + p + 'last" autocomplete="off" maxlength="60" required></label>' +
      '<label>Date of birth<input type="date" name="' + p + 'birth" required></label>' +
      '<label>Grade entering<select name="' + p + 'grade" required><option value="">Choose…</option>' +
      GRADES.map(function (g) { return "<option>" + g + "</option>"; }).join("") + "</select></label>" +
      '<label class="full">Current school<input name="' + p + 'school" autocomplete="off" maxlength="120" required placeholder="Or “None” if not in school yet"></label>' +
      (n > 1 ? '<p class="full"><button type="button" class="tour-remove">Remove child ' + n + "</button></p>" : "") +
      "</fieldset>";
  }

  function form(t) {
    return '<form class="info tour-form" id="tour-form" novalidate>' +
      "<h3>Sign up for " + esc(t.label) + "</h3>" +
      "<fieldset><legend>Parent/Guardian</legend>" +
      '<label>First name<input name="parent_first" autocomplete="given-name" maxlength="60" required></label>' +
      '<label>Last name<input name="parent_last" autocomplete="family-name" maxlength="60" required></label>' +
      '<label>Email<input type="email" name="email" autocomplete="email" maxlength="120" required></label>' +
      '<label>Phone<input type="tel" name="phone" autocomplete="tel" maxlength="30" required></label>' +
      '<label class="full">Street address<input name="street" autocomplete="street-address" maxlength="120" required></label>' +
      '<label>City<input name="city" autocomplete="address-level2" maxlength="60" required></label>' +
      '<label>State<input name="state" autocomplete="address-level1" maxlength="20" required value="MD"></label>' +
      '<label>ZIP code<input name="zip" autocomplete="postal-code" inputmode="numeric" maxlength="10" required></label>' +
      "</fieldset>" +
      '<div id="tour-children">' + child(1) + "</div>" +
      '<p><button type="button" class="btn outline" id="tour-add">Add another child</button></p>' +
      "<fieldset><legend>One more thing</legend>" +
      '<label class="full">How did you hear about IBA?<input name="heard_about" maxlength="300" required></label>' +
      '<label class="full">Anything you’d like us to know? <span class="opt">(optional)</span><textarea name="notes" maxlength="500" rows="2"></textarea></label>' +
      "</fieldset>" +
      '<label class="hp" aria-hidden="true">Leave this field blank<input name="website" tabindex="-1" autocomplete="off"></label>' +
      '<p class="lunch-fine">You’ll get a confirmation email right away. Each tour takes ' + t.spots + " families.</p>" +
      '<div id="tour-status" role="status" aria-live="polite"></div>' +
      '<p><button class="btn" type="submit">Sign up</button></p>' +
      "</form>";
  }

  function wire(t) {
    var f = document.getElementById("tour-form");
    var status = document.getElementById("tour-status");
    function show(cls, html) { status.className = "notice " + cls; status.innerHTML = html; }
    // A field that is missing or wrong is marked (red border and a line under it) until it is fixed.
    function mark(name, message) {
      var input = f.elements[name], label = input.closest("label"), note = label.querySelector(".field-err");
      input.setAttribute("aria-invalid", message ? "true" : "false");
      if (message && !note) {
        note = document.createElement("span");
        note.className = "field-err";
        note.id = "err-" + name;
        label.appendChild(note);
        input.setAttribute("aria-describedby", note.id);
      }
      if (note) { note.textContent = message || ""; note.hidden = !message; }
    }
    var box = document.getElementById("tour-children"), add = document.getElementById("tour-add");
    function kids() { return Array.prototype.slice.call(box.querySelectorAll(".tour-child")); }
    function renumber() {
      // Keep the numbers 1, 2, 3… after a child is removed, carrying what was typed.
      kids().forEach(function (fs, i) {
        var n = i + 1, old = fs.getAttribute("data-n");
        if (String(n) === old) return;
        fs.setAttribute("data-n", n);
        fs.querySelector("legend").textContent = "Child " + n;
        Array.prototype.forEach.call(fs.querySelectorAll("[name]"), function (el) { el.name = el.name.replace(/^c\d+_/, "c" + n + "_"); });
        var rm = fs.querySelector(".tour-remove");
        if (rm) rm.textContent = "Remove child " + n;
      });
      add.hidden = kids().length >= MAX_CHILDREN;
    }
    add.addEventListener("click", function () {
      var n = kids().length + 1;
      if (n > MAX_CHILDREN) return;
      box.insertAdjacentHTML("beforeend", child(n));
      var last = kids()[n - 1];
      // Most brothers and sisters share a last name: start with the first child's.
      last.querySelector("[name=c" + n + "_last]").value = f.elements.c1_last.value;
      last.querySelector("[name=c" + n + "_first]").focus();
      renumber();
    });
    // form-memory.js: make room for every child in a saved draft.
    f.ibaEnsure = function (counts) {
      var want = Object.keys(counts).filter(function (k) { return /^c\d+_first$/.test(k); }).length;
      while (kids().length < Math.min(want, MAX_CHILDREN)) { box.insertAdjacentHTML("beforeend", child(kids().length + 1)); renumber(); }
    };
    box.addEventListener("click", function (e) {
      var b = e.target.closest(".tour-remove");
      if (!b) return;
      b.closest(".tour-child").remove();
      renumber();
    });
    f.addEventListener("input", function (e) {
      if (e.target.getAttribute("aria-invalid") === "true") mark(e.target.name, "");
      if (status.classList.contains("err") && !f.querySelector("[aria-invalid=true]")) { status.className = ""; status.innerHTML = ""; }
    });
    f.addEventListener("submit", function (e) {
      e.preventDefault();
      var el = f.elements;
      function v(name) { return el[name] ? el[name].value.trim() : ""; }
      var b = {
        tour: t.id, parent_first: v("parent_first"), parent_last: v("parent_last"),
        email: v("email"), phone: v("phone"), street: v("street"), city: v("city"), state: v("state"), zip: v("zip"),
        heard_about: v("heard_about"), notes: v("notes"), website: el.website.value,
        children: kids().map(function (fs) {
          var p = "c" + fs.getAttribute("data-n") + "_";
          return { first: v(p + "first"), last: v(p + "last"), birth: v(p + "birth"), grade: v(p + "grade"), school: v(p + "school") };
        })
      };
      var today = new Date().toISOString().slice(0, 10);
      var checks = [
        ["parent_first", !b.parent_first, "Please enter your first name."],
        ["parent_last", !b.parent_last, "Please enter your last name."],
        ["email", !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(b.email), "Please enter an email address like name@example.com."],
        ["phone", !b.phone, "Please enter a phone number."],
        ["street", !b.street, "Please enter your street address."],
        ["city", !b.city, "Please enter your city."],
        ["state", !b.state, "Please enter your state."],
        ["zip", !b.zip, "Please enter your ZIP code."]
      ];
      b.children.forEach(function (c, i) {
        var p = "c" + (i + 1) + "_";
        checks.push([p + "first", !c.first, "Please enter the child’s first name."],
          [p + "last", !c.last, "Please enter the child’s last name."],
          [p + "birth", !/^\d{4}-\d{2}-\d{2}$/.test(c.birth) || c.birth >= today || c.birth < "1995-01-01", "Please enter the date of birth."],
          [p + "grade", !c.grade, "Please choose the grade they’d start in."],
          [p + "school", !c.school, "Please enter their current school, or “None”."]);
      });
      checks.push(["heard_about", !b.heard_about, "Please tell us how you heard about IBA."]);
      var first = null, count = 0;
      checks.forEach(function (c) {
        mark(c[0], c[1] ? c[2] : "");
        if (c[1]) { count++; first = first || f.elements[c[0]]; }
      });
      if (first) {
        show("err", count === 1 ? "Please fix the field marked in red." : "Please fix the " + count + " fields marked in red.");
        first.focus();
        return;
      }
      var btn = f.querySelector("button[type=submit]");
      btn.disabled = true; btn.textContent = "Signing up…";
      fetch(api + "/tour", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(b) })
        .then(function (r) { return r.json(); })
        .then(function (d) {
          if (d.ok) {
            if (window.ibaFormSent) window.ibaFormSent(f); 
            done[t.id] = { email_sent: d.email_sent };
            taken = taken || {};
            taken[t.id] = (taken[t.id] || 0) + 1;
            render();
            panel.scrollIntoView({ block: "start" });
          } else if (d.code === "full" || d.code === "busy") {
            loadTaken().then(function () { render('<div class="notice err">' + esc(d.error) + "</div>"); });
          } else {
            show("err", esc(d.error || "Something went wrong. Please try again or call the office."));
            btn.disabled = false; btn.textContent = "Sign up";
          }
        })
        .catch(function () {
          show("err", "We couldn’t reach the sign-up service. Please check your connection and try again, or call the office at (301) 856-1616.");
          btn.disabled = false; btn.textContent = "Sign up";
        });
    });
  }

  list.addEventListener("click", function (e) {
    var b = e.target.closest(".tour-pick");
    if (!b) return;
    open = b.getAttribute("data-id");
    render();
    panel.scrollIntoView({ block: "start", behavior: "smooth" });
    var first = document.querySelector("#tour-form [name=parent_first]");
    if (first) first.focus({ preventScroll: true });
  });

  if (schedule) render();
  // The published list may be newer than a page kept in a browser's cache; the counts come from the service.
  var fresh = fetch(app.getAttribute("data-schedule"), { cache: "no-store" }).then(function (r) { return r.json(); })
    .then(function (s) { schedule = s; if (taken || loadError) render(null, true); })
    .catch(function () { /* keep the tours that came with the page */ });
  Promise.all([fresh, loadTaken()]).then(function () { if (schedule) render(null, true); });
})();
