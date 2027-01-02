// Transcript request form (see worker/src/transcripts.js). The fees and the payment link come from the
// request service, which checks every request again, so nothing here is trusted.
(function () {
  var f = document.getElementById("tr-form");
  if (!f || !window.fetch) return;
  var api = f.getAttribute("data-api");
  var status = document.getElementById("tr-status");
  var done = document.getElementById("tr-done");
  var fees = null;
  // Card form for everyone (fees.card), or only on this page opened with ?cardtest while the office tests it.
  var cardTest = /[?&]cardtest\b/.test(location.search);
  function card() { return !!fees && (fees.card || (fees.card_test && cardTest)); }
  f.hidden = false;

  // CAPTCHA before the card step (Cloudflare Turnstile), only when the service sends its site key (fees.captcha).
  var capBox = document.getElementById("tr-captcha"), capId = null, capLoading = false;
  function needsCaptcha() { return who() === "alumni" && card() && !!fees.captcha; }
  function showCaptcha() {
    if (!capBox) return;
    capBox.hidden = !needsCaptcha();
    if (capBox.hidden || capLoading) return;
    capLoading = true;
    var s = document.createElement("script");
    s.src = "https://challenges.cloudflare.com/turnstile/v0/api.js?render=explicit";
    s.onload = function () {
      capId = window.turnstile.render(capBox, { sitekey: fees.captcha, action: "transcript-pay", size: "flexible", theme: "light" });
    };
    s.onerror = function () { capLoading = false; }; // tries again on the next change to the form
    document.head.appendChild(s);
  }
  function captchaToken() { return (capId && window.turnstile.getResponse(capId)) || ""; }

  function esc(s) {
    return String(s == null ? "" : s).replace(/[&<>"']/g, function (c) {
      return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c];
    });
  }
  function money(n) { return "$" + Number(n).toFixed(2).replace(/\.00$/, ""); }
  function val(name) { var el = f.elements[name]; return el ? String(el.value || "").trim() : ""; }
  function who() { var c = f.querySelector("input[name=who]:checked"); return c ? c.value : ""; }
  function show(cls, html) { status.className = "notice " + cls; status.innerHTML = html; }
  function toggle(sel, on) {
    Array.prototype.forEach.call(f.querySelectorAll(sel), function (el) { el.hidden = !on; });
  }

  function feeLine() {
    var line = document.getElementById("tr-fee-line");
    if (!fees || !line) return;
    var parts = [];
    if (fees.fee_student) parts.push("Current students: " + money(fees.fee_student) + ", added to your Gradelink account.");
    if (fees.fee_alumni) parts.push("Alumni: " + money(fees.fee_alumni) + ((fees.pay_url || card()) ? ", paid online as the last step of this form" + (fees.pay_total > fees.fee_alumni ? " (" + money(fees.pay_total) + " with the card processing fee)." : ".") : ", collected by the school office."));
    line.textContent = parts.length ? parts.join(" ") + " We send the transcript once the fee is paid." : "There is no fee for transcripts.";
    var later = document.getElementById("tr-pay-later"), link = document.getElementById("tr-pay-later-link");
    if (later && link && fees.fee_alumni && fees.pay_url) {
      link.href = fees.pay_url;
      link.textContent = "Pay the " + money(fees.pay_total > fees.fee_alumni ? fees.pay_total : fees.fee_alumni) + " fee";
      later.hidden = false;
    }
  }

  // Alumni who pay online see that paying is the next step before they press the button.
  function submitLabel() {
    if (who() === "alumni" && fees && fees.fee_alumni && (fees.pay_url || card()))
      return (card() ? "Continue to payment (" : "Submit and pay ") +
        money(fees.pay_total > fees.fee_alumni ? fees.pay_total : fees.fee_alumni) + (card() ? ")" : "");
    return "Submit request";
  }

  function update() {
    var w = who(), d = val("delivery");
    toggle(".tr-rest", !!w);
    toggle(".tr-student", w === "student");
    toggle(".tr-alumni", w === "alumni");
    toggle(".tr-parent", w === "student" && val("relation") === "parent");
    toggle(".tr-other", val("reason") === "Other");
    toggle(".tr-send", d === "mail" || d === "email");
    toggle(".tr-mail", d === "mail");
    toggle(".tr-email", d === "email");
    showCaptcha();
    var btn = f.querySelector("button[type=submit]");
    if (!btn.disabled) btn.textContent = submitLabel();
    var consent = f.querySelector(".tr-consent-text");
    consent.textContent = (w === "student" && val("relation") === "parent")
      ? "I am this student’s parent or guardian, and I authorize Independent Baptist Academy to release this transcript as described above."
      : "I am the student named above, and I authorize Independent Baptist Academy to release my transcript as described above.";
  }

  f.addEventListener("change", update);
  f.addEventListener("input", function () { if (status.classList.contains("err")) { status.className = ""; status.innerHTML = ""; } });

  f.addEventListener("submit", function (e) {
    e.preventDefault();
    var w = who(), d = val("delivery"), parent = w === "student" && val("relation") === "parent";
    var b = { who: w, consent: f.elements.consent.checked, website: f.elements.website.value };
    ["student_first", "student_last", "former_name", "birth_date", "grade", "class_year", "relation", "requester_name",
      "email", "phone", "kind", "copies", "reason", "reason_other", "delivery", "send_to", "attention", "recipient_email",
      "street", "street2", "city", "state", "zip", "notes", "signature"].forEach(function (n) { b[n] = val(n); });
    var problems = [];
    if (!b.student_first || !b.student_last) problems.push("the student’s first and last name");
    if (!b.birth_date) problems.push("the date of birth");
    if (w === "student" && !b.grade) problems.push("the grade");
    if (w === "alumni" && !/^\d{4}$/.test(b.class_year)) problems.push("the year you graduated or last attended");
    if (parent && !b.requester_name) problems.push("your name");
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(b.email)) problems.push("a valid email address");
    if (!b.phone) problems.push("a phone number");
    if (!b.kind) problems.push("official or unofficial");
    if (!b.reason) problems.push("the reason");
    if (b.reason === "Other" && !b.reason_other) problems.push("the reason for the request");
    if (!d) problems.push("how to deliver it");
    if ((d === "mail" || d === "email") && !b.send_to) problems.push("who it goes to");
    if (d === "mail" && !(b.street && b.city && b.state && b.zip)) problems.push("the full mailing address");
    if (d === "email" && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(b.recipient_email)) problems.push("the recipient’s email address");
    if (!b.consent || !b.signature) problems.push("the release check box and your typed signature");
    if (problems.length) { show("err", "Please enter " + esc(problems.join(", ")) + "."); return; }
    if (needsCaptcha()) {
      b.captcha = captchaToken();
      if (!b.captcha) {
        showCaptcha();
        show("err", "Please finish the “verify you are human” check above, then try again. If you don’t see it, reload the page or call the office at (301) 856-1616.");
        return;
      }
    }

    var btn = f.querySelector("button[type=submit]");
    btn.disabled = true; btn.textContent = "Sending…";
    if (w === "alumni" && card()) { if (!fees.card) b.card_test = true; startCard(b, btn); }
    else send(b, btn);
  });

  // Alumni pay by card on the page first (North's secure card form); the request is saved once the payment goes through.
  function startCard(b, btn) {
    var sent = JSON.stringify(b);
    if (b.captcha) { delete b.captcha; window.turnstile.reset(capId); } // each check works once
    fetch(api + "/transcript/checkout", { method: "POST", headers: { "Content-Type": "application/json" }, body: sent })
      .then(function (r) { return r.json(); })
      .then(function (r) {
        if (!r.ok) {
          show("err", esc(r.error || "We couldn’t open the payment form. Please try again or call the office."));
          btn.disabled = false; btn.textContent = submitLabel();
          return;
        }
        f.hidden = true;
        done.innerHTML = '<div class="notice tr-paystep"><p class="tr-step">Step 2 of 2</p>' +
          "<h2>Pay the " + money(r.amount) + " transcript fee</h2>" +
          "<p>Your request is sent as soon as your payment goes through. You can pay by credit or debit card, bank account (ACH), Apple Pay or Google Pay.</p>" +
          '<div id="tr-card" class="tr-card"><p>Loading the secure payment form…</p></div>' +
          '<p id="tr-card-status" role="status"></p>' +
          '<p><button type="button" class="btn-link" id="tr-card-back">Go back and change my request</button></p></div>';
        document.getElementById("tr-card-back").addEventListener("click", function () {
          done.innerHTML = ""; f.hidden = false; btn.disabled = false; btn.textContent = submitLabel();
        });
        done.scrollIntoView({ block: "start" });
        loadCheckout(function (ok) {
          if (!ok) { cardError("We couldn’t load the payment form. Please try again or call the office at (301) 856-1616."); return; }
          window.checkout.mount(r.token, "tr-card").then(function () {
            window.checkout.onPaymentComplete(function () {
              var st = document.getElementById("tr-card-status");
              if (st) st.textContent = "Payment received. Sending your request…";
              var back = document.getElementById("tr-card-back");
              if (back) back.hidden = true;
              b.pay_token = r.token;
              send(b, null);
            });
          }).catch(function () { cardError("We couldn’t load the payment form. Please try again or call the office at (301) 856-1616."); });
        });
      })
      .catch(function () {
        show("err", "We couldn’t reach the request service. Please check your connection and try again, or call the office at (301) 856-1616.");
        btn.disabled = false; btn.textContent = submitLabel();
      });
  }

  function loadCheckout(cb) {
    if (window.checkout && window.checkout.mount) { cb(true); return; }
    var s = document.createElement("script");
    s.src = "https://checkout.north.com/checkout.js";
    s.onload = function () { cb(!!(window.checkout && window.checkout.mount)); };
    s.onerror = function () { cb(false); };
    document.head.appendChild(s);
  }

  function cardError(msg) {
    var st = document.getElementById("tr-card-status");
    if (st) { st.className = "notice err"; st.textContent = msg; }
  }

  function send(b, btn) {
    fetch(api + "/transcript", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(b) })
      .then(function (r) { return r.json(); })
      .then(function (r) {
        if (!r.ok) {
          if (!btn) { cardError(r.error || "Something went wrong. Please call the office at (301) 856-1616."); return; }
          show("err", esc(r.error || "Something went wrong. Please try again or call the office."));
          btn.disabled = false; btn.textContent = submitLabel();
          return;
        }
        if (window.ibaFormSent) window.ibaFormSent(f); 
        var w = b.who, fee = w === "alumni" ? r.fee_alumni : r.fee_student, pay = "";
        if (fee && r.paid) pay = "<p><b>Your transcript fee is paid.</b> Thank you!</p>";
        else if (fee && w === "student") pay = "<p>The " + money(fee) + " transcript fee will be added to your Gradelink account. We’ll send the transcript once it is paid.</p>";
        else if (fee && r.pay_url) {
          var total = r.pay_total > fee ? r.pay_total : fee;
          f.hidden = true;
          done.innerHTML = '<div class="notice tr-paystep" role="status"><p class="tr-step">Step 2 of 2</p>' +
            "<h2>Pay the " + money(total) + " transcript fee</h2>" +
            "<p>We saved your request (number <b>" + esc(r.request_id) + "</b>), but <b>we can’t start on it until the fee is paid.</b></p>" +
            "<p>On the payment page, type <b>" + esc(r.request_id) + "</b> and the student’s name in the “Request number and student name” box.</p>" +
            '<p><a class="btn" href="' + esc(r.pay_url) + '" target="_blank" rel="noopener">Pay ' + money(total) + " now</a></p>" +
            "<p>A confirmation email with this payment link is on its way" + (r.email_sent ? "" : " (if it doesn’t arrive, please call the office)") +
            '. Questions? Call <a href="tel:3018561616">(301) 856-1616</a>.</p></div>';
          done.scrollIntoView({ block: "start" });
          return;
        }
        else if (fee) pay = "<p>There is a " + money(fee) + " transcript fee. The school office will contact you to collect it.</p>";
        f.hidden = true;
        done.innerHTML = '<div class="notice ok" role="status"><p><b>Thank you! We received your request.</b> Your request number is <b>' +
          esc(r.request_id) + "</b>.</p>" + pay + "<p>A confirmation email is on its way" +
          (r.email_sent ? "" : " (if it doesn’t arrive, please call the office)") +
          '. Questions? Call <a href="tel:3018561616">(301) 856-1616</a>.</p></div>';
        done.scrollIntoView({ block: "start" });
      })
      .catch(function () {
        if (!btn) { cardError("Your payment went through, but we couldn’t reach the request service. Please call the office at (301) 856-1616."); return; }
        show("err", "We couldn’t reach the request service. Please check your connection and try again, or call the office at (301) 856-1616.");
        btn.disabled = false; btn.textContent = submitLabel();
      });
  }

  update();
  fetch(api + "/transcripts", { cache: "no-store" }).then(function (r) { return r.json(); })
    .then(function (d) { if (d.ok) { fees = d; feeLine(); update(); } }).catch(function () { /* the general fee line stays */ });
})();
