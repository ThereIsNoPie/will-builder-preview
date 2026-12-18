/* Will Builder task pane. All data stays in the pane and the open document:
   nothing is sent to any server. */
(function () {
  "use strict";

  var WB = window.WillBuilder;
  var LS_LIBRARY = "willbuilder.library.v1";
  var LS_DRAFT = "willbuilder.draft.v1";
  var ATTESTATION = "Attestation";

  var inWord = false;
  var library = loadLibrary();
  var draft = loadDraft();
  var expandedId = null;
  var dragId = null;
  var editingCode = null;
  var statusTimer = null;

  /* ---------- small helpers ---------- */

  function $(id) { return document.getElementById(id); }

  function el(tag, props, children) {
    var node = document.createElement(tag);
    if (props) Object.keys(props).forEach(function (k) {
      if (k === "class") node.className = props[k];
      else if (k === "text") node.textContent = props[k];
      else if (k.slice(0, 2) === "on") node.addEventListener(k.slice(2), props[k]);
      else if (props[k] !== false && props[k] != null) node.setAttribute(k, props[k] === true ? "" : props[k]);
    });
    (children || []).forEach(function (c) { if (c) node.appendChild(typeof c === "string" ? document.createTextNode(c) : c); });
    return node;
  }

  function readStore(key) {
    try { var raw = localStorage.getItem(key); return raw ? JSON.parse(raw) : null; } catch (e) { return null; }
  }
  function writeStore(key, value) {
    try {
      if (value == null) localStorage.removeItem(key);
      else localStorage.setItem(key, JSON.stringify(value));
    } catch (e) { /* storage unavailable: work continues for this session only */ }
  }

  function defaultLibrary() {
    return (window.WILL_DEFAULT_LIBRARY || []).map(function (c) {
      return { code: c.code, title: c.title, category: c.category, text: c.text };
    });
  }
  function loadLibrary() {
    var saved = readStore(LS_LIBRARY);
    return Array.isArray(saved) && saved.length ? saved : defaultLibrary();
  }
  function saveLibrary() { writeStore(LS_LIBRARY, library); }

  function emptyDraft() {
    return {
      client: { name: "", address: "", occupation: "" },
      items: [],
      options: { headings: false, footer: true, attestation: "ATT1", attestationFields: {} },
    };
  }
  function loadDraft() {
    var d = readStore(LS_DRAFT), base = emptyDraft();
    if (!d || typeof d !== "object") return base;
    return {
      client: Object.assign(base.client, d.client || {}),
      items: Array.isArray(d.items) ? d.items : [],
      options: Object.assign(base.options, d.options || {}),
    };
  }
  function saveDraft() { writeStore(LS_DRAFT, draft); }

  function findCode(code) {
    var key = String(code || "").trim().toUpperCase();
    for (var i = 0; i < library.length; i++) if (library[i].code.toUpperCase() === key) return library[i];
    return null;
  }

  function newId() { return "i" + Date.now().toString(36) + Math.random().toString(36).slice(2, 6); }

  function status(message, kind) {
    var node = $("status");
    clearTimeout(statusTimer);
    if (!message) { node.hidden = true; return; }
    node.textContent = message;
    node.className = "status" + (kind === "error" ? " is-error" : kind === "warn" ? " is-warn" : "");
    node.hidden = false;
    if (kind !== "error") statusTimer = setTimeout(function () { node.hidden = true; }, 7000);
  }

  // Office add-ins cannot use window.confirm, so confirmations are inline.
  function confirmIn(node, message, buttons) {
    node.innerHTML = "";
    node.appendChild(el("div", { text: message }));
    node.appendChild(el("div", { class: "row" }, buttons.map(function (b) {
      return el("button", { class: "btn" + (b.primary ? " primary" : ""), text: b.label, onclick: function () { node.hidden = true; if (b.run) b.run(); } });
    })));
    node.hidden = false;
  }

  /* ---------- will tab: client and options ---------- */

  function bindClient() {
    [["client-name", "name"], ["client-address", "address"], ["client-occupation", "occupation"]].forEach(function (pair) {
      var input = $(pair[0]);
      input.value = draft.client[pair[1]] || "";
      input.oninput = function () { draft.client[pair[1]] = input.value; saveDraft(); };
    });
  }

  function renderOptions() {
    $("opt-headings").checked = !!draft.options.headings;
    $("opt-footer").checked = !!draft.options.footer;
    var select = $("opt-attestation");
    select.innerHTML = "";
    select.appendChild(el("option", { value: "", text: "None" }));
    library.filter(function (c) { return c.category === ATTESTATION; }).forEach(function (c) {
      select.appendChild(el("option", { value: c.code, text: c.code + " - " + c.title }));
    });
    select.value = findCode(draft.options.attestation) ? draft.options.attestation : "";
    renderAttestationFields();
  }

  function renderAttestationFields() {
    var box = $("attestation-fields");
    box.innerHTML = "";
    var clause = findCode(draft.options.attestation);
    if (!clause) return;
    WB.fieldNames(clause.text).forEach(function (name) {
      box.appendChild(fieldInput(name, draft.options.attestationFields, null));
    });
  }

  function fieldInput(name, values, onChange) {
    var input = el("input", { type: "text", autocomplete: "off", value: values[name] || "" });
    input.addEventListener("input", function () {
      values[name] = input.value;
      saveDraft();
      if (onChange) onChange();
    });
    return el("label", null, [name, input]);
  }

  /* ---------- will tab: search and add ---------- */

  function renderCategories() {
    var cats = [];
    library.forEach(function (c) { if (c.category && c.category !== ATTESTATION && cats.indexOf(c.category) < 0) cats.push(c.category); });
    var select = $("cat-filter"), current = select.value;
    select.innerHTML = "";
    select.appendChild(el("option", { value: "", text: "All categories" }));
    cats.forEach(function (c) { select.appendChild(el("option", { value: c, text: c })); });
    select.value = cats.indexOf(current) >= 0 ? current : "";
    var list = $("cat-list");
    list.innerHTML = "";
    cats.concat([ATTESTATION]).forEach(function (c) { list.appendChild(el("option", { value: c })); });
  }

  function search(query, category, includeAttestation) {
    var q = String(query || "").trim().toLowerCase();
    var scored = [];
    library.forEach(function (c, index) {
      if (!includeAttestation && c.category === ATTESTATION) return;
      if (category && c.category !== category) return;
      var score = 0;
      if (q) {
        var code = c.code.toLowerCase();
        if (code === q) score = 4;
        else if (code.indexOf(q) === 0) score = 3;
        else if ((c.title + " " + c.category).toLowerCase().indexOf(q) >= 0) score = 2;
        else if (c.text.toLowerCase().indexOf(q) >= 0) score = 1;
        else return;
      }
      scored.push({ clause: c, score: score, index: index });
    });
    scored.sort(function (a, b) { return b.score - a.score || a.index - b.index; });
    return scored.map(function (s) { return s.clause; });
  }

  function renderResults() {
    var list = $("results");
    var query = $("code-search").value;
    var found = search(query, $("cat-filter").value, false);
    list.innerHTML = "";
    found.forEach(function (c, i) {
      list.appendChild(el("li", { class: i === 0 && query.trim() ? "is-first" : "", title: c.text, onclick: function () { addCodes([c.code]); } }, [
        el("span", { class: "code", text: c.code }),
        el("span", { class: "ttl", text: c.title }),
        el("span", { class: "cat", text: c.category || "" }),
      ]));
    });
  }

  function addCodes(codes) {
    var added = [], missing = [];
    codes.forEach(function (code) {
      var c = findCode(code);
      if (!c) { missing.push(code); return; }
      if (c.category === ATTESTATION) {
        draft.options.attestation = c.code;
        added.push(c.code + " (attestation)");
        return;
      }
      draft.items.push({ id: newId(), code: c.code, title: c.title, text: c.text, fields: {} });
      added.push(c.code);
    });
    saveDraft();
    renderSelected();
    renderOptions();
    if (missing.length) status("No such code: " + missing.join(", "), "warn");
    else if (added.length) status("Added " + added.join(", "));
  }

  function onSearchEnter() {
    var input = $("code-search");
    var tokens = input.value.split(/[\s,;]+/).filter(Boolean);
    if (!tokens.length) return;
    if (tokens.every(findCode)) addCodes(tokens);
    else {
      var found = search(input.value, $("cat-filter").value, false);
      if (!found.length) { status("Nothing matches \"" + input.value.trim() + "\"", "warn"); return; }
      addCodes([found[0].code]);
    }
    input.value = "";
    renderResults();
  }

  /* ---------- will tab: selected clauses ---------- */

  function moveItem(from, to) {
    if (to < 0 || to >= draft.items.length || from === to) return;
    var item = draft.items.splice(from, 1)[0];
    draft.items.splice(to, 0, item);
    saveDraft();
    renderSelected();
  }

  // Drag to reorder, built on pointer events. The browser's own drag-and-drop
  // does not fire inside Word's task pane or on touch screens; pointer events
  // work with a mouse, a finger and a pen.
  function enableDrag(handle, li, fromIndex) {
    var list = $("selected");
    var active = false, slot = fromIndex;

    function rows() { return Array.prototype.slice.call(list.children); }

    function clearMarks() {
      rows().forEach(function (row) { row.classList.remove("drop-before", "drop-after"); });
    }

    // The slot is the gap the item would drop into: 0 is above the first row.
    function slotAt(y) {
      var n = 0;
      rows().forEach(function (row) {
        var box = row.getBoundingClientRect();
        if (y > box.top + box.height / 2) n++;
      });
      return n;
    }

    function mark() {
      clearMarks();
      if (slot === fromIndex || slot === fromIndex + 1) return;
      var all = rows();
      if (slot < all.length) all[slot].classList.add("drop-before");
      else all[all.length - 1].classList.add("drop-after");
    }

    function finish(e, commit) {
      if (!active) return;
      active = false;
      dragId = null;
      try { handle.releasePointerCapture(e.pointerId); } catch (err) { /* already released */ }
      li.classList.remove("is-dragging");
      clearMarks();
      if (commit) moveItem(fromIndex, slot > fromIndex ? slot - 1 : slot);
    }

    handle.addEventListener("pointerdown", function (e) {
      if (e.button != null && e.button > 0) return;
      e.preventDefault();
      active = true;
      dragId = fromIndex;
      slot = fromIndex;
      try { handle.setPointerCapture(e.pointerId); } catch (err) { /* capture is optional */ }
      li.classList.add("is-dragging");
    });
    handle.addEventListener("pointermove", function (e) {
      if (!active) return;
      e.preventDefault();
      if (e.clientY < 70) window.scrollBy(0, -14);
      else if (e.clientY > window.innerHeight - 120) window.scrollBy(0, 14);
      slot = slotAt(e.clientY);
      mark();
    });
    handle.addEventListener("pointerup", function (e) { finish(e, true); });
    handle.addEventListener("pointercancel", function (e) { finish(e, false); });
  }

  function badgeText(item) {
    var n = WB.unfilledCount(item.text, item.fields);
    return n ? n + " to fill" : "";
  }

  function renderSelected() {
    var list = $("selected");
    list.innerHTML = "";
    draft.items.forEach(function (item, index) {
      var badge = el("span", { class: "badge", text: badgeText(item) });
      badge.hidden = !badge.textContent;
      var updateBadge = function () { badge.textContent = badgeText(item); badge.hidden = !badge.textContent; };
      var toggle = function () { expandedId = expandedId === item.id ? null : item.id; renderSelected(); };

      var handle = el("span", { class: "handle", title: "Drag to reorder", text: "⠇" });
      var head = el("div", { class: "item-head" }, [
        handle,
        el("span", { class: "num", text: String(index + 1) }),
        el("span", { class: "code" + (item.code ? "" : " free"), text: item.code || "TEXT" }),
        el("span", { class: "ttl", title: item.text, text: item.title || "Free-text clause", onclick: toggle }),
        badge,
        el("button", { class: "icon up", title: "Move up", "aria-label": "Move up", text: "↑", disabled: index === 0, onclick: function () { moveItem(index, index - 1); } }),
        el("button", { class: "icon", title: "Move down", "aria-label": "Move down", text: "↓", disabled: index === draft.items.length - 1, onclick: function () { moveItem(index, index + 1); } }),
        el("button", { class: "icon", title: "Remove", "aria-label": "Remove", text: "✕", onclick: function () {
          draft.items.splice(index, 1); saveDraft(); renderSelected();
        } }),
      ]);
      var li = el("li", null, [head]);
      enableDrag(handle, li, index);

      if (expandedId === item.id) li.appendChild(itemBody(item, updateBadge));
      list.appendChild(li);
    });
    $("selected-empty").hidden = draft.items.length > 0;
    $("sel-count").textContent = draft.items.length ? "(" + draft.items.length + ")" : "";
  }

  function itemBody(item, updateBadge) {
    var fieldsBox = el("div");
    var renderFields = function () {
      fieldsBox.innerHTML = "";
      WB.fieldNames(item.text).forEach(function (name) { fieldsBox.appendChild(fieldInput(name, item.fields, updateBadge)); });
    };
    renderFields();

    var title = el("input", { type: "text", autocomplete: "off", value: item.title || "" });
    title.addEventListener("input", function () { item.title = title.value; saveDraft(); });

    var text = el("textarea", { rows: "5" });
    text.value = item.text;
    text.addEventListener("input", function () { item.text = text.value; saveDraft(); updateBadge(); });
    text.addEventListener("change", renderFields);

    return el("div", { class: "item-body" }, [
      fieldsBox,
      el("label", null, ["Heading", title]),
      el("label", null, ["Wording for this will", text]),
      el("div", { class: "row" }, [
        el("button", { class: "btn", text: "Insert at cursor", title: "Insert just this clause after the paragraph the cursor is in", onclick: function () { insertAtCursor(item); } }),
        el("button", { class: "btn", text: "Done", onclick: function () { expandedId = null; renderSelected(); } }),
      ]),
    ]);
  }

  /* ---------- building and writing the will ---------- */

  function buildState() {
    var att = findCode(draft.options.attestation);
    return {
      client: draft.client,
      items: draft.items,
      options: {
        headings: !!draft.options.headings,
        attestation: att ? { text: att.text, fields: draft.options.attestationFields } : null,
      },
    };
  }

  function unfilledTotal() {
    var n = draft.items.reduce(function (sum, item) { return sum + WB.unfilledCount(item.text, item.fields); }, 0);
    if (!draft.client.name.trim()) n++;
    if (!draft.client.address.trim()) n++;
    return n;
  }

  function showPreview() {
    $("preview-page").innerHTML = WB.toHtml(WB.buildBlocks(buildState()));
    $("preview-pane").hidden = false;
    $("preview-pane").scrollTop = 0;
  }

  function doneMessage(verb) {
    var n = unfilledTotal();
    return n ? verb + ". " + n + " field" + (n === 1 ? "" : "s") + " still to fill: highlighted yellow in the document." : verb + ".";
  }

  function createWill(mode) {
    if (!draft.items.length) { status("Add at least one code first.", "warn"); return; }
    if (!inWord) { showPreview(); return; }
    var ooxml = WB.toOoxml(WB.buildBlocks(buildState()));
    Word.run(function (context) {
      var body = context.document.body;
      body.load("text");
      return context.sync().then(function () {
        if (!mode && body.text.trim()) {
          confirmIn($("confirm"), "This document already has text in it.", [
            { label: "Replace it", primary: true, run: function () { createWill("Replace"); } },
            { label: "Add at end", run: function () { createWill("End"); } },
            { label: "Cancel" },
          ]);
          return null;
        }
        body.insertOoxml(ooxml, mode || "Replace");
        if (draft.options.footer) {
          context.document.sections.getFirst().getFooter("Primary").insertOoxml(WB.footerOoxml(), "Replace");
        }
        return context.sync().then(function () { status(doneMessage("Will created"), unfilledTotal() ? "warn" : "ok"); });
      });
    }).catch(showError);
  }

  function insertAtCursor(item) {
    if (!inWord) { status("Insert at cursor works inside Word only.", "warn"); return; }
    var ooxml = WB.toOoxml(WB.clauseBlocks(item, { headings: !!draft.options.headings }, draft.client));
    Word.run(function (context) {
      // Add an empty paragraph after the one holding the cursor, then swap the
      // clause into it. The clause styles carry the numbering, so the inserted
      // clause joins the will's numbered list and later clauses renumber.
      var anchor = context.document.getSelection().paragraphs.getLast();
      var blank = anchor.insertParagraph("", "After");
      blank.getRange("Whole").insertOoxml(ooxml, "Replace");
      return context.sync().then(function () { status("Inserted " + (item.code || "clause") + " after the cursor paragraph."); });
    }).catch(showError);
  }

  function showError(error) {
    status("Word could not complete that: " + (error && error.message ? error.message : error), "error");
  }

  /* ---------- codes tab ---------- */

  function renderLibrary() {
    var list = $("lib-list");
    list.innerHTML = "";
    search($("lib-search").value, "", true).forEach(function (c) {
      list.appendChild(el("li", { title: c.text }, [
        el("span", { class: "code", text: c.code }),
        el("span", { class: "ttl", text: c.title }),
        el("span", { class: "cat", text: c.category || "" }),
        el("button", { class: "icon", title: "Edit", "aria-label": "Edit " + c.code, text: "✎", onclick: function () { openEditor(c); } }),
        el("button", { class: "icon", title: "Delete", "aria-label": "Delete " + c.code, text: "✕", onclick: function () {
          confirmIn($("lib-confirm"), "Delete code " + c.code + "?", [
            { label: "Delete", primary: true, run: function () {
              library = library.filter(function (x) { return x !== c; });
              libraryChanged("Deleted " + c.code);
            } },
            { label: "Cancel" },
          ]);
        } }),
      ]));
    });
  }

  function libraryChanged(message) {
    saveLibrary();
    renderCategories();
    renderResults();
    renderOptions();
    renderLibrary();
    if (message) status(message);
  }

  function openEditor(clause) {
    editingCode = clause ? clause.code : null;
    $("lib-editor-title").textContent = clause ? "Edit " + clause.code : "New code";
    $("ed-code").value = clause ? clause.code : "";
    $("ed-title").value = clause ? clause.title : "";
    $("ed-category").value = clause ? clause.category : "";
    $("ed-text").value = clause ? clause.text : "";
    $("ed-error").hidden = true;
    $("lib-editor").hidden = false;
    $("lib-editor").scrollIntoView({ block: "start" });
    $(clause ? "ed-text" : "ed-code").focus();
  }

  function saveEditor() {
    var entry = {
      code: $("ed-code").value.trim().toUpperCase(),
      title: $("ed-title").value.trim(),
      category: $("ed-category").value.trim() || "Other",
      text: $("ed-text").value.replace(/\s+$/, ""),
    };
    var problem = "";
    if (!entry.code) problem = "Enter a code.";
    else if (/[\s,;]/.test(entry.code)) problem = "A code cannot contain spaces, commas or semicolons.";
    else if (!entry.text.trim()) problem = "Enter the wording.";
    else if (findCode(entry.code) && entry.code !== (editingCode || "").toUpperCase()) problem = "Code " + entry.code + " already exists.";
    if (problem) { $("ed-error").textContent = problem; $("ed-error").hidden = false; return; }
    if (!entry.title) entry.title = entry.code;
    var existing = editingCode ? findCode(editingCode) : null;
    if (existing) Object.assign(existing, entry);
    else library.push(entry);
    $("lib-editor").hidden = true;
    libraryChanged("Saved " + entry.code);
  }

  function parseCsv(text) {
    var rows = [], row = [], cell = "", quoted = false;
    for (var i = 0; i < text.length; i++) {
      var ch = text[i];
      if (quoted) {
        if (ch === '"' && text[i + 1] === '"') { cell += '"'; i++; }
        else if (ch === '"') quoted = false;
        else cell += ch;
      } else if (ch === '"') quoted = true;
      else if (ch === ",") { row.push(cell); cell = ""; }
      else if (ch === "\n" || ch === "\r") {
        if (ch === "\r" && text[i + 1] === "\n") i++;
        row.push(cell); cell = "";
        if (row.some(function (c) { return c.trim(); })) rows.push(row);
        row = [];
      } else cell += ch;
    }
    row.push(cell);
    if (row.some(function (c) { return c.trim(); })) rows.push(row);
    if (!rows.length) return [];
    var header = rows[0].map(function (h) { return h.trim().toLowerCase(); });
    var cols = { code: header.indexOf("code"), title: header.indexOf("title"), category: header.indexOf("category"), text: header.indexOf("text") };
    if (cols.code < 0 || cols.text < 0) cols = { code: 0, title: 1, category: 2, text: 3 };
    else rows.shift();
    return rows.map(function (r) {
      return { code: r[cols.code], title: cols.title >= 0 ? r[cols.title] : "", category: cols.category >= 0 ? r[cols.category] : "", text: r[cols.text] };
    });
  }

  function importText(text) {
    var entries;
    var trimmed = text.replace(/^﻿/, "").trim();
    try {
      if (trimmed[0] === "[" || trimmed[0] === "{") {
        var data = JSON.parse(trimmed);
        entries = Array.isArray(data) ? data : data.codes;
      } else entries = parseCsv(trimmed);
    } catch (e) { entries = null; }
    if (!Array.isArray(entries)) { status("That file could not be read as .json or .csv.", "error"); return; }
    var added = 0, updated = 0, skipped = 0;
    entries.forEach(function (raw) {
      var entry = raw && {
        code: String(raw.code || "").trim().toUpperCase(),
        title: String(raw.title || "").trim(),
        category: String(raw.category || "").trim() || "Other",
        text: String(raw.text || "").trim(),
      };
      if (!entry || !entry.code || !entry.text || /[\s,;]/.test(entry.code)) { skipped++; return; }
      if (!entry.title) entry.title = entry.code;
      var existing = findCode(entry.code);
      if (existing) { Object.assign(existing, entry); updated++; }
      else { library.push(entry); added++; }
    });
    libraryChanged("Imported: " + added + " new, " + updated + " updated" + (skipped ? ", " + skipped + " skipped (no code or wording)" : "") + ".");
  }

  function exportLibrary() {
    var json = JSON.stringify(library, null, 2);
    var box = $("lib-confirm");
    box.innerHTML = "";
    var area = el("textarea", { rows: "6", readonly: true });
    area.value = json;
    box.appendChild(el("div", { text: library.length + " codes. Download the file, or copy the text below." }));
    box.appendChild(area);
    box.appendChild(el("div", { class: "row" }, [
      el("button", { class: "btn primary", text: "Download", onclick: function () {
        var link = el("a", { href: URL.createObjectURL(new Blob([json], { type: "application/json" })), download: "will-codes.json" });
        document.body.appendChild(link); link.click(); link.remove();
      } }),
      el("button", { class: "btn", text: "Select all", onclick: function () { area.focus(); area.select(); } }),
      el("button", { class: "btn", text: "Close", onclick: function () { box.hidden = true; } }),
    ]));
    box.hidden = false;
  }

  /* ---------- wiring ---------- */

  function showTab(name) {
    ["will", "codes"].forEach(function (t) {
      var active = t === name;
      $("tab-" + t).hidden = !active;
      $("tabbtn-" + t).classList.toggle("is-active", active);
      $("tabbtn-" + t).setAttribute("aria-selected", active ? "true" : "false");
    });
    $("actions").hidden = name !== "will";
    if (name === "codes") renderLibrary();
  }

  function boot() {
    bindClient();
    renderCategories();
    renderResults();
    renderSelected();
    renderOptions();

    $("tabbtn-will").onclick = function () { showTab("will"); };
    $("tabbtn-codes").onclick = function () { showTab("codes"); };

    $("code-search").addEventListener("input", renderResults);
    $("code-search").addEventListener("keydown", function (e) { if (e.key === "Enter") { e.preventDefault(); onSearchEnter(); } });
    $("cat-filter").addEventListener("change", renderResults);

    $("add-free").onclick = function () {
      var item = { id: newId(), code: "", title: "", text: "", fields: {} };
      draft.items.push(item);
      expandedId = item.id;
      saveDraft();
      renderSelected();
    };

    $("opt-headings").onchange = function () { draft.options.headings = this.checked; saveDraft(); };
    $("opt-footer").onchange = function () { draft.options.footer = this.checked; saveDraft(); };
    $("opt-attestation").onchange = function () { draft.options.attestation = this.value; saveDraft(); renderAttestationFields(); };

    $("create").onclick = function () { createWill(); };
    $("preview").onclick = showPreview;
    $("preview-close").onclick = function () { $("preview-pane").hidden = true; };
    $("clear").onclick = function () {
      confirmIn($("confirm"), "Clear the client details and all codes in this will?", [
        { label: "Clear", primary: true, run: function () {
          draft = emptyDraft(); expandedId = null; saveDraft();
          bindClient(); renderSelected(); renderOptions(); status("Cleared.");
        } },
        { label: "Cancel" },
      ]);
    };

    $("lib-search").addEventListener("input", renderLibrary);
    $("lib-new").onclick = function () { openEditor(null); };
    $("ed-save").onclick = saveEditor;
    $("ed-cancel").onclick = function () { $("lib-editor").hidden = true; };
    $("lib-export").onclick = exportLibrary;
    $("lib-import").onclick = function () { $("lib-file").click(); };
    $("lib-file").addEventListener("change", function () {
      var file = this.files && this.files[0];
      if (!file) return;
      var reader = new FileReader();
      reader.onload = function () { importText(String(reader.result || "")); };
      reader.readAsText(file);
      this.value = "";
    });
    $("lib-reset").onclick = function () {
      confirmIn($("lib-confirm"), "Reset to the built-in sample codes? Codes you added or edited here will be lost.", [
        { label: "Reset", primary: true, run: function () { library = defaultLibrary(); writeStore(LS_LIBRARY, null); libraryChanged("Codes reset."); } },
        { label: "Cancel" },
      ]);
    };
  }

  function setHost(isWord) {
    inWord = isWord;
    $("mode-note").hidden = isWord;
  }

  boot();
  if (window.Office && Office.onReady) {
    Office.onReady(function (info) { setHost(!!info && info.host === Office.HostType.Word); });
  } else {
    setHost(false);
  }
})();
