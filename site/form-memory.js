// Saves what people type in the site's forms so it isn't lost, and fills in details they typed before.
// Everything stays in this browser's own storage (localStorage): nothing here is sent anywhere.
//  - A draft of each form is saved as they type and comes back if the page is closed or refreshed
//    (kept 30 days). It is deleted once the form is sent.
//  - After a form is sent, the person's name, email, phone and address (and hot lunch students) are kept,
//    and fill in the empty boxes of the next form on any page.
//  - A line above a filled-in form offers "Start over" (this form) and "Not you? Clear saved info" (everything).
// The form scripts call window.ibaFormSent(form) when the school's service accepted a form. A form with
// data-no-memory (the Teacher Portal password box) is left alone. A form with repeating blocks can set
// form.ibaEnsure(counts) to add blocks before a draft is put back (counts: field name -> how many).
(function () {
  if (window.ibaFormMemory) return;
  var store;
  try { store = window.localStorage; store.setItem("ibaTest", "1"); store.removeItem("ibaTest"); } catch (e) { return; } // private browsing
  var PROFILE = "ibaProfile", DRAFT = "ibaDraft:", DAYS = 30;
  var SKIP_TYPES = /^(password|file|hidden|submit|button|reset|image)$/;

  function read(key) { try { return JSON.parse(store.getItem(key) || "null"); } catch (e) { return null; } }
  function write(key, value) { try { store.setItem(key, JSON.stringify(value)); } catch (e) { /* storage full */ } }
  function profile() { return read(PROFILE) || {}; }

  // What a field means for the remembered details, by its name (the same names are used by every form).
  // Transcripts: the student's name and the mailing address are the recipient's, not the requester's.
  function meaning(form, el) {
    var n = el.name, tr = form.id === "tr-form";
    if (n === "email") return "email";
    if (n === "phone" || (el.type === "tel" && /^q\d+$/.test(n))) return "phone"; // a Phone question on an office form
    if (n === "parent_first") return "first";
    if (n === "parent_last") return "last";
    if (n === "name" || n === "parent_name" || n === "requester_name") return "full";
    if (tr) return "";
    if (n === "street" || n === "street2" || n === "city" || n === "state" || n === "zip") return n;
    return "";
  }
  function fields(form) {
    return Array.prototype.filter.call(form.elements, function (el) {
      return el.name && el.name !== "website" && !SKIP_TYPES.test(el.type || "") && !el.closest("[data-no-memory]");
    });
  }
  function key(form) { return DRAFT + location.pathname + "#" + (form.id || form.getAttribute("data-form") || "form"); }
  // The form's shape (its tick boxes, choices and lists). If the office changed the form since the draft was saved,
  // only the typed answers come back, so a tick can't land on a different day or question.
  function shape(form) {
    var s = fields(form).map(function (el) {
      if (el.type === "checkbox" || el.type === "radio") return el.name + "=" + el.value;
      if (el.tagName === "SELECT") return el.name + ":" + Array.prototype.map.call(el.options, function (o) { return o.value; }).join("|");
      return "";
    }).join(",");
    var h = 0;
    for (var i = 0; i < s.length; i++) h = (h * 31 + s.charCodeAt(i)) | 0;
    return String(h);
  }
  function fire(el) {
    el.dispatchEvent(new Event("input", { bubbles: true }));
    el.dispatchEvent(new Event("change", { bubbles: true }));
  }
  // What a field holds before anyone types (only a change from it counts as something to save).
  function initial(el) {
    if (el.type === "checkbox" || el.type === "radio") return el.defaultChecked;
    if (el.tagName === "SELECT") {
      for (var i = 0; i < el.options.length; i++) if (el.options[i].defaultSelected) return el.options[i].value;
      return el.options.length ? el.options[0].value : "";
    }
    return el.defaultValue;
  }
  function isText(el) { return el.tagName === "TEXTAREA" || (el.tagName === "INPUT" && !/^(checkbox|radio)$/.test(el.type)); }

  function saveDraft(form) {
    if (form.ibaSent) return;
    var values = [], counts = {}, any = false;
    fields(form).forEach(function (el) {
      counts[el.name] = (counts[el.name] || 0) + 1;
      var v = (el.type === "checkbox" || el.type === "radio") ? el.checked : el.value;
      if (v !== initial(el)) any = true;
      values.push([el.name, el.type === "checkbox" || el.type === "radio" ? el.value : "", v]);
    });
    if (!any) { store.removeItem(key(form)); return; }
    write(key(form), { t: Date.now(), shape: form.ibaShape, counts: counts, values: values });
  }

  function restoreDraft(form) {
    var d = read(key(form));
    if (!d) return false;
    if (Date.now() - d.t > DAYS * 864e5) { store.removeItem(key(form)); return false; }
    if (typeof form.ibaEnsure === "function") form.ibaEnsure(d.counts || {});
    var sameShape = d.shape === form.ibaShape, seen = {}, els = fields(form), put = false;
    d.values.forEach(function (row) {
      var name = row[0], opt = row[1], v = row[2], k = name + "=" + opt;
      var i = seen[k] = (seen[k] || 0) + 1, n = 0, el = null;
      for (var j = 0; j < els.length && !el; j++) if (els[j].name === name && (opt ? els[j].value === opt : true) && ++n === i) el = els[j];
      if (!el || el.disabled) return;
      if (el.type === "checkbox" || el.type === "radio") {
        if (!sameShape || el.checked === v) return;
        el.checked = v;
      } else {
        if (el.tagName === "SELECT" && (!sameShape || !Array.prototype.some.call(el.options, function (o) { return o.value === v && !o.disabled; }))) return;
        if (!isText(el) && el.tagName !== "SELECT") return;
        if (el.value === v) return;
        el.value = v;
      }
      put = true;
      fire(el);
    });
    return put;
  }

  function fillProfile(form) {
    var p = profile(), put = false;
    if (!p.first && p.full) { var i = p.full.lastIndexOf(" "); if (i > 0) { p.first = p.full.slice(0, i); p.last = p.full.slice(i + 1); } }
    if (!p.full && p.first && p.last) p.full = p.first + " " + p.last;
    fields(form).forEach(function (el) {
      var m = meaning(form, el);
      if (!m || !p[m] || el.value || el.disabled || !isText(el)) return;
      el.value = p[m]; put = true; fire(el);
    });
    // Hot lunch: the students from the last order (the parent still picks the days).
    if (form.id === "lunch-order" && p.kids && p.kids.length && typeof form.ibaEnsure === "function") {
      var names = form.querySelectorAll("[name=student]");
      if (names.length === 1 && !names[0].value) {
        form.ibaEnsure({ student: p.kids.length });
        var boxes = form.querySelectorAll(".lunch-child");
        p.kids.forEach(function (k, n) {
          var c = boxes[n];
          if (!c) return;
          var s = c.querySelector("[name=student]"), g = c.querySelector("[name=grade]");
          s.value = k.name; fire(s);
          if (g && Array.prototype.some.call(g.options, function (o) { return o.value === k.grade; })) { g.value = k.grade; fire(g); }
        });
        put = true;
      }
    }
    return put;
  }

  function note(form, restored) {
    if (form.previousElementSibling && form.previousElementSibling.classList.contains("fm-note")) return;
    var p = document.createElement("p");
    p.className = "fm-note";
    p.innerHTML = (restored ? "We brought back what you typed here before." : "We filled in your details from last time.") +
      ' <button type="button" class="fm-again">Start over</button>' +
      ' <button type="button" class="fm-forget">Not you? Clear saved info</button>';
    form.parentNode.insertBefore(p, form);
    function clearForm() {
      store.removeItem(key(form));
      form.reset();
      fields(form).forEach(fire);
      p.remove();
    }
    p.querySelector(".fm-again").addEventListener("click", clearForm);
    p.querySelector(".fm-forget").addEventListener("click", function () { forget(); clearForm(); });
  }

  // Deletes everything this script kept in this browser (optionally only the drafts of one part of the site).
  function forget(pathPrefix) {
    var drop = [];
    for (var i = 0; i < store.length; i++) {
      var k = store.key(i);
      if (k === PROFILE && !pathPrefix) drop.push(k);
      else if (k && k.indexOf(DRAFT) === 0 && (!pathPrefix || k.indexOf(DRAFT + pathPrefix) === 0)) drop.push(k);
    }
    drop.forEach(function (k) { store.removeItem(k); });
  }

  function remember(form) {
    var p = profile();
    fields(form).forEach(function (el) {
      var m = meaning(form, el), v = (el.value || "").trim();
      if (!m || !v || !isText(el)) return;
      p[m] = v;
      if (m === "full") { delete p.first; delete p.last; }
      if (m === "first" || m === "last") delete p.full;
    });
    if (form.id === "lunch-order") {
      p.kids = Array.prototype.map.call(form.querySelectorAll(".lunch-child"), function (c) {
        return { name: c.querySelector("[name=student]").value.trim(), grade: c.querySelector("[name=grade]").value };
      }).filter(function (k) { return k.name; });
    }
    write(PROFILE, p);
  }

  function watch(form) {
    if (form.ibaWatched || form.hasAttribute("data-no-memory") || !fields(form).length) return;
    form.ibaWatched = true;
    form.ibaShape = shape(form);
    var restored = restoreDraft(form), filled = fillProfile(form);
    if (restored || filled) note(form, restored);
    var timer = null;
    function later() { clearTimeout(timer); timer = setTimeout(function () { saveDraft(form); }, 300); }
    form.addEventListener("input", later);
    form.addEventListener("change", later);
    window.addEventListener("pagehide", function () { if (timer) saveDraft(form); });
  }

  window.ibaFormSent = function (form) {
    if (!form) return;
    form.ibaSent = true;
    store.removeItem(key(form));
    remember(form);
    var n = form.previousElementSibling;
    if (n && n.classList.contains("fm-note")) n.remove();
  };
  window.ibaFormMemory = { watch: watch, forget: forget };

  function scan(root) { Array.prototype.forEach.call((root || document).querySelectorAll("form"), watch); }
  // Run after the page's own form scripts (they are deferred too), and watch forms they add later
  // (tour and conference sign-ups, the Teacher Portal).
  function start() {
    scan();
    if (window.MutationObserver) new MutationObserver(function (list) {
      list.forEach(function (m) {
        Array.prototype.forEach.call(m.addedNodes, function (node) {
          if (node.nodeType !== 1) return;
          if (node.tagName === "FORM") watch(node); else scan(node);
        });
      });
    }).observe(document.body, { childList: true, subtree: true });
  }
  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", start); else start();
})();
