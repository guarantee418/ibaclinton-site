// Report Student Absence form in The Kings Corner (see worker/src/absences.js). The service checks every report
// again, saves it on the Absences tab of the office workbook and emails the parent, the office and the teacher.
(function () {
  var f = document.getElementById("ab-form"), status = document.getElementById("ab-status");
  if (!f || !window.fetch) return;
  f.hidden = false;
  function show(cls, html) { status.className = "notice " + cls; status.innerHTML = html; status.scrollIntoView({block: "center"}); }
  // A missing or wrong field gets a red border and its own line under it until it is fixed.
  function mark(el, msg) {
    var label = el.closest("label"), note = label && label.querySelector(".field-err");
    el.setAttribute("aria-invalid", msg ? "true" : "false");
    if (msg && !note && label) {
      note = document.createElement("span");
      note.className = "field-err";
      note.id = "ab-err-" + el.name;
      label.appendChild(note);
      el.setAttribute("aria-describedby", note.id);
    }
    if (note) { note.textContent = msg; note.hidden = !msg; }
  }
  f.addEventListener("input", function (e) { if (e.target.getAttribute("aria-invalid") === "true") mark(e.target, ""); });
  f.addEventListener("change", function (e) { if (e.target.getAttribute("aria-invalid") === "true") mark(e.target, ""); });
  f.addEventListener("submit", function (e) {
    e.preventDefault();
    var b = {};
    Array.prototype.forEach.call(f.elements, function (el) { if (el.name && el.type !== "file") b[el.name] = el.value.trim(); });
    var bad = [];
    Array.prototype.forEach.call(f.querySelectorAll("input[name], select[name], textarea[name]"), function (el) {
      if (el.name === "website" || el.type === "file") return;
      var msg = "";
      if (el.required && !el.value.trim()) msg = "Please fill this in.";
      else if (el.name === "details" && b.reason === "Other" && !b.details) msg = "Please tell us the reason.";
      else if (el.type === "email" && el.value && !el.checkValidity()) msg = "Please enter an email address like name@example.com.";
      else if (!el.checkValidity()) msg = el.validationMessage || "Please check this.";
      mark(el, msg);
      if (msg) bad.push(el);
    });
    if (bad.length) {
      show("err", bad.length === 1 ? "Please fix the field marked in red." : "Please fix the " + bad.length + " fields marked in red.");
      bad[0].focus();
      return;
    }
    var btn = f.querySelector("button[type=submit]"), fileEl = f.querySelector("input[type=file]");
    btn.disabled = true; btn.textContent = "Sending…";
    readDoc(fileEl && fileEl.files && fileEl.files[0])
      .then(function (doc) {
        if (doc) b.document = doc;
        return fetch(f.getAttribute("data-api") + "/absence", {method: "POST", headers: {"Content-Type": "application/json"}, body: JSON.stringify(b)});
      })
      .then(function (r) { return r.json(); })
      .then(function (d) {
        if (!d.ok) throw new Error(d.error || "");
        if (window.ibaFormSent) window.ibaFormSent(f); f.reset(); f.hidden = true;
        show("ok", "<b>Thank you!</b> The absence was reported to the school office" + (d.teacher_told === false ? "" : " and your child’s teacher") +
          (b.document ? ", and your document went to the office. " : ". ") +
          "A confirmation email is on its way" + (d.email_sent ? "." : " (if it doesn’t arrive, please call the office)."));
      })
      .catch(function (err) {
        btn.disabled = false; btn.textContent = "Report absence";
        if (err && err.field && fileEl) { mark(fileEl, err.message); fileEl.focus(); }
        var msg = String(err.message || "").replace(/[<>&]/g, "");
        show("err", "Sorry, your report didn’t go through" + (msg ? " (" + msg + ")" : "") +
          ". Please try again, or call <a href=\"tel:3018561616\">(301) 856-1616</a>.");
      });
  });

  // The optional document, as { name, type, data } (base64). A photo is shrunk to at most 2000 px (JPEG) so it
  // uploads quickly from a phone; a PDF is sent as it is, up to 4 MB.
  var MAX = 4 * 1024 * 1024;
  function readDoc(file) {
    if (!file) return Promise.resolve(null);
    var pdf = /pdf$/i.test(file.type) || /\.pdf$/i.test(file.name);
    var fail = function (msg) { var e = new Error(msg); e.field = true; return e; };
    if (pdf) {
      if (file.size > MAX) return Promise.reject(fail("This PDF is larger than 4 MB. Please send a smaller one, or a photo of the note."));
      return toBase64(file).then(function (data) { return {name: file.name, type: "application/pdf", data: data}; });
    }
    if (!/^image\//i.test(file.type) && !/\.(jpe?g|png|heic|heif)$/i.test(file.name)) {
      return Promise.reject(fail("Please choose a PDF or a photo."));
    }
    return shrink(file).catch(function () { return file; }).then(function (blob) {
      if (blob.size > MAX) throw fail("This photo is too large. Please choose a smaller one.");
      return toBase64(blob).then(function (data) {
        return {name: blob === file ? file.name : file.name.replace(/\.[^.]*$/, "") + ".jpg",
          type: blob.type || file.type, data: data};
      });
    });
  }
  function shrink(file) {
    return new Promise(function (resolve, reject) {
      var url = URL.createObjectURL(file), img = new Image();
      img.onload = function () {
        var s = Math.min(1, 2000 / Math.max(img.naturalWidth, img.naturalHeight));
        var c = document.createElement("canvas");
        c.width = Math.round(img.naturalWidth * s); c.height = Math.round(img.naturalHeight * s);
        var g = c.getContext("2d");
        g.fillStyle = "#fff"; g.fillRect(0, 0, c.width, c.height); g.drawImage(img, 0, 0, c.width, c.height);
        URL.revokeObjectURL(url);
        if (!c.toBlob) return reject(new Error("no toBlob"));
        c.toBlob(function (blob) { return blob ? resolve(blob) : reject(new Error("no blob")); }, "image/jpeg", 0.85);
      };
      img.onerror = function () { URL.revokeObjectURL(url); reject(new Error("can't read")); };
      img.src = url;
    });
  }
  function toBase64(blob) {
    return new Promise(function (resolve, reject) {
      var r = new FileReader();
      r.onload = function () { resolve(String(r.result).replace(/^[^,]*,/, "")); };
      r.onerror = function () { reject(new Error("Couldn’t read the document")); };
      r.readAsDataURL(blob);
    });
  }
})();
