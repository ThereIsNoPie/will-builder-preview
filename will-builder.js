/*
 * Will Builder - document generator.
 *
 * Pure functions, no Office or DOM dependencies, so the same code runs in the
 * Word task pane, in a plain browser (preview) and under Node (tests).
 *
 * Clause text conventions:
 *   - one paragraph per line
 *   - a line starting with "* "  is a lettered sub-paragraph  (a), (b) ...
 *   - a line starting with "** " is a roman sub-sub-paragraph (i), (ii) ...
 *   - [Square brackets] mark a field to fill in. [Testator name],
 *     [Testator address] and [Testator occupation] fill from the client details.
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.WillBuilder = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  var FIELD_RE = /\[([^\[\]\n]{1,80})\]/g;
  var CLIENT_FIELDS = {
    "testator name": "name",
    "testator address": "address",
    "testator occupation": "occupation",
  };

  /* ---------- fields ---------- */

  function fieldNames(text) {
    var seen = {}, out = [], m;
    FIELD_RE.lastIndex = 0;
    while ((m = FIELD_RE.exec(text || ""))) {
      var name = m[1].trim();
      var key = name.toLowerCase();
      if (CLIENT_FIELDS[key] || seen[key]) continue;
      seen[key] = true;
      out.push(name);
    }
    return out;
  }

  function lookup(values, name) {
    if (!values) return "";
    if (values[name] != null) return String(values[name]).trim();
    var key = name.toLowerCase();
    for (var k in values) {
      if (k.toLowerCase() === key) return String(values[k]).trim();
    }
    return "";
  }

  function unfilledCount(text, values) {
    return fieldNames(text).filter(function (n) { return !lookup(values, n); }).length;
  }

  // Turn a line of clause text into runs, substituting field values.
  // Fields with no value stay as highlighted [placeholders].
  function toRuns(text, values, client, base) {
    var runs = [], last = 0, m;
    base = base || {};
    function push(t, extra) {
      if (!t) return;
      var r = { text: t };
      if (base.bold) r.bold = true;
      if (extra) for (var k in extra) r[k] = extra[k];
      runs.push(r);
    }
    FIELD_RE.lastIndex = 0;
    while ((m = FIELD_RE.exec(text))) {
      push(text.slice(last, m.index));
      var name = m[1].trim();
      var clientKey = CLIENT_FIELDS[name.toLowerCase()];
      var value = clientKey ? String((client && client[clientKey]) || "").trim() : lookup(values, name);
      if (value) push(value);
      else push("[" + name + "]", { highlight: true });
      last = m.index + m[0].length;
    }
    push(text.slice(last));
    return runs;
  }

  /* ---------- model ---------- */

  function clientRun(client, key, label, extra) {
    var v = String((client && client[key]) || "").trim();
    var r = v ? { text: extra && extra.upper ? v.toUpperCase() : v } : { text: "[" + label + "]", highlight: true };
    if (extra && extra.bold) r.bold = true;
    return r;
  }

  // Blocks for one clause. Used for the whole will and for "insert at cursor".
  function clauseBlocks(item, options, client) {
    var blocks = [];
    var lines = String(item.text || "").split(/\r?\n/).map(function (l) { return l.trim(); }).filter(Boolean);
    var heading = options && options.headings && item.title ? String(item.title).trim() : "";
    var numbered = false;
    if (heading) {
      blocks.push({ type: "clause", heading: true, runs: [{ text: heading.toUpperCase(), bold: true }] });
      numbered = true;
    }
    lines.forEach(function (line) {
      var type = "text";
      if (/^\*\*\s+/.test(line)) { type = "sub2"; line = line.replace(/^\*\*\s+/, ""); }
      else if (/^\*\s+/.test(line)) { type = "sub"; line = line.replace(/^\*\s+/, ""); }
      if (!numbered) { type = "clause"; numbered = true; }
      blocks.push({ type: type, runs: toRuns(line, item.fields, client) });
    });
    if (!blocks.length) blocks.push({ type: "clause", runs: [{ text: "[Clause wording]", highlight: true }] });
    return blocks;
  }

  // state = { client:{name,address,occupation}, items:[{title,text,fields}],
  //           options:{headings, attestation:{text,fields}} }
  function buildBlocks(state) {
    var client = state.client || {};
    var options = state.options || {};
    var blocks = [];

    blocks.push({ type: "title", runs: [{ text: "LAST WILL AND TESTAMENT", bold: true }] });
    blocks.push({ type: "title2", runs: [{ text: "of  " }, clientRun(client, "name", "Testator name", { upper: true, bold: true })] });

    var opening = [
      { text: "THIS IS THE LAST WILL AND TESTAMENT", bold: true },
      { text: " of me, " },
      clientRun(client, "name", "Testator name", { upper: true, bold: true }),
      { text: " of " },
      clientRun(client, "address", "Testator address"),
    ];
    if (String(client.occupation || "").trim()) {
      opening.push({ text: ", " }, { text: String(client.occupation).trim() });
    }
    opening.push({ text: "." });
    blocks.push({ type: "opening", runs: opening });

    (state.items || []).forEach(function (item) {
      blocks = blocks.concat(clauseBlocks(item, options, client));
    });

    var att = options.attestation;
    if (att && att.text) {
      blocks.push({ type: "dated", runs: [{ text: "DATED this ............ day of ........................................ 20........" }] });
      blocks.push({
        type: "execution",
        attest: String(att.text).split(/\r?\n/).map(function (l) { return l.trim(); }).filter(Boolean)
          .map(function (l) { return toRuns(l, att.fields, client); }),
      });
    }
    return blocks;
  }

  /* ---------- OOXML ---------- */

  var W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  var STYLE = {
    title: "WillTitle", title2: "WillTitle", opening: "WillBody", clause: "WillClause",
    text: "WillClauseText", sub: "WillSub", sub2: "WillSub2", dated: "WillBody",
  };

  function esc(s) {
    return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  }

  function runXml(r) {
    var rPr = (r.bold ? "<w:b/>" : "") + (r.size ? '<w:sz w:val="' + r.size + '"/>' : "") +
      (r.highlight ? '<w:highlight w:val="yellow"/>' : "");
    return "<w:r>" + (rPr ? "<w:rPr>" + rPr + "</w:rPr>" : "") +
      '<w:t xml:space="preserve">' + esc(r.text) + "</w:t></w:r>";
  }

  function paraXml(styleId, runs, pPrExtra) {
    return '<w:p><w:pPr><w:pStyle w:val="' + styleId + '"/>' + (pPrExtra || "") + "</w:pPr>" +
      (runs || []).map(runXml).join("") + "</w:p>";
  }

  function blockXml(b) {
    if (b.type === "execution") return executionXml(b);
    var extra = "";
    if (b.type === "title") extra = '<w:spacing w:after="60"/>';
    if (b.type === "title2") extra = '<w:spacing w:after="360"/>';
    if (b.type === "dated") extra = '<w:keepNext/><w:spacing w:before="480" w:after="360"/><w:jc w:val="left"/>';
    if (b.heading) extra = "<w:keepNext/><w:rPr><w:b/></w:rPr>";
    return paraXml(STYLE[b.type] || "WillBody", b.runs, extra);
  }

  function signLine(label, keepNext) {
    return '<w:p><w:pPr><w:pStyle w:val="WillSign"/>' + (keepNext ? "<w:keepNext/>" : "") +
      '<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="000000"/></w:pBdr>' +
      '<w:spacing w:before="720" w:after="0"/></w:pPr></w:p>' +
      paraXml("WillSign", [{ text: label }], (keepNext ? "<w:keepNext/>" : "") + '<w:spacing w:after="160"/>');
  }

  function leaderLine(label) {
    return '<w:p><w:pPr><w:pStyle w:val="WillSign"/><w:keepNext/>' +
      '<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="4100"/></w:tabs>' +
      '<w:spacing w:before="200" w:after="0"/></w:pPr>' +
      (label ? '<w:r><w:t xml:space="preserve">' + esc(label) + " </w:t></w:r>" : "") + "<w:r><w:tab/></w:r></w:p>";
  }

  function cellXml(inner) {
    return '<w:tc><w:tcPr><w:tcW w:w="2500" w:type="pct"/></w:tcPr>' + inner + "</w:tc>";
  }

  function executionXml(b) {
    var attest = b.attest.map(function (runs) {
      return paraXml("WillSign", runs, '<w:keepNext/><w:spacing w:after="120"/>');
    }).join("");
    var witness = function (n) {
      return signLine("Signature of witness " + n, true) + leaderLine("Full name:") +
        leaderLine("Address:") + leaderLine("") + leaderLine("Occupation:");
    };
    return '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblLayout w:type="fixed"/>' +
      '<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="284" w:type="dxa"/></w:tblCellMar></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="4513"/><w:gridCol w:w="4513"/></w:tblGrid>' +
      "<w:tr><w:trPr><w:cantSplit/></w:trPr>" + cellXml(attest) + cellXml(signLine("Signature of testator", true)) + "</w:tr>" +
      "<w:tr><w:trPr><w:cantSplit/></w:trPr>" + cellXml(witness(1)) + cellXml(witness(2)) + "</w:tr>" +
      "</w:tbl>" + paraXml("WillBody", [], '<w:spacing w:after="0"/>');
  }

  function stylesXml() {
    function style(id, name, basedOn, pPr, rPr) {
      return '<w:style w:type="paragraph" w:customStyle="1" w:styleId="' + id + '"><w:name w:val="' + name + '"/>' +
        '<w:basedOn w:val="' + basedOn + '"/><w:qFormat/>' +
        (pPr ? "<w:pPr>" + pPr + "</w:pPr>" : "") + (rPr ? "<w:rPr>" + rPr + "</w:rPr>" : "") + "</w:style>";
    }
    var font = '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:color w:val="000000"/>';
    return '<w:styles xmlns:w="' + W_NS + '">' +
      '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
      style("WillBody", "Will Body", "Normal",
        '<w:spacing w:before="0" w:after="200" w:line="276" w:lineRule="auto"/><w:ind w:left="0" w:firstLine="0"/><w:jc w:val="both"/>',
        font + '<w:sz w:val="22"/><w:szCs w:val="22"/>') +
      style("WillTitle", "Will Title", "WillBody", '<w:keepNext/><w:jc w:val="center"/>', '<w:sz w:val="28"/><w:szCs w:val="28"/>') +
      style("WillClause", "Will Clause", "WillBody",
        '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:ind w:left="567" w:hanging="567"/>') +
      style("WillClauseText", "Will Clause Text", "WillBody", '<w:ind w:left="567"/>') +
      style("WillSub", "Will Sub-clause", "WillBody",
        '<w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr><w:ind w:left="1134" w:hanging="567"/>') +
      style("WillSub2", "Will Sub-sub-clause", "WillBody",
        '<w:numPr><w:ilvl w:val="2"/><w:numId w:val="1"/></w:numPr><w:ind w:left="1701" w:hanging="567"/>') +
      style("WillSign", "Will Signing", "WillBody", '<w:spacing w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="left"/>',
        '<w:sz w:val="20"/><w:szCs w:val="20"/>') +
      "</w:styles>";
  }

  function numberingXml() {
    function lvl(i, fmt, text, style, left) {
      return '<w:lvl w:ilvl="' + i + '"><w:start w:val="1"/><w:numFmt w:val="' + fmt + '"/><w:pStyle w:val="' + style + '"/>' +
        '<w:lvlText w:val="' + text + '"/><w:lvlJc w:val="left"/>' +
        '<w:pPr><w:ind w:left="' + left + '" w:hanging="567"/></w:pPr></w:lvl>';
    }
    return '<w:numbering xmlns:w="' + W_NS + '">' +
      '<w:abstractNum w:abstractNumId="0"><w:nsid w:val="57494C4C"/><w:multiLevelType w:val="multilevel"/><w:tmpl w:val="57494C31"/>' +
      lvl(0, "decimal", "%1", "WillClause", 567) +
      lvl(1, "lowerLetter", "(%2)", "WillSub", 1134) +
      lvl(2, "lowerRoman", "(%3)", "WillSub2", 1701) +
      "</w:abstractNum>" +
      '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>';
  }

  // Wrap body XML in a flat OPC package, the format Word's insertOoxml takes.
  function packageXml(bodyXml, withStyles) {
    var relNs = "http://schemas.openxmlformats.org/package/2006/relationships";
    var docRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    var ct = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
    var parts =
      '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml" pkg:padding="512"><pkg:xmlData>' +
      '<Relationships xmlns="' + relNs + '"><Relationship Id="rId1" Type="' + docRel + '/officeDocument" Target="word/document.xml"/></Relationships>' +
      "</pkg:xmlData></pkg:part>";
    if (withStyles) {
      parts +=
        '<pkg:part pkg:name="/word/_rels/document.xml.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml" pkg:padding="256"><pkg:xmlData>' +
        '<Relationships xmlns="' + relNs + '">' +
        '<Relationship Id="rId1" Type="' + docRel + '/styles" Target="styles.xml"/>' +
        '<Relationship Id="rId2" Type="' + docRel + '/numbering" Target="numbering.xml"/>' +
        "</Relationships></pkg:xmlData></pkg:part>";
    }
    parts += '<pkg:part pkg:name="/word/document.xml" pkg:contentType="' + ct + 'document.main+xml"><pkg:xmlData>' +
      '<w:document xmlns:w="' + W_NS + '"><w:body>' + bodyXml + "</w:body></w:document></pkg:xmlData></pkg:part>";
    if (withStyles) {
      parts += '<pkg:part pkg:name="/word/styles.xml" pkg:contentType="' + ct + 'styles+xml"><pkg:xmlData>' + stylesXml() + "</pkg:xmlData></pkg:part>" +
        '<pkg:part pkg:name="/word/numbering.xml" pkg:contentType="' + ct + 'numbering+xml"><pkg:xmlData>' + numberingXml() + "</pkg:xmlData></pkg:part>";
    }
    return '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">' + parts + "</pkg:package>";
  }

  function toOoxml(blocks) {
    return packageXml(blocks.map(blockXml).join(""), true);
  }

  // Page footer: a signing line for the testator and both witnesses, and page x of y.
  function footerOoxml() {
    var rPr = '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr>';
    function t(s) { return "<w:r>" + rPr + '<w:t xml:space="preserve">' + esc(s) + "</w:t></w:r>"; }
    var tab = "<w:r>" + rPr + "<w:tab/></w:r>";
    function field(code) { return '<w:fldSimple w:instr=" ' + code + ' \\* MERGEFORMAT ">' + t("1") + "</w:fldSimple>"; }
    var body =
      '<w:p><w:pPr><w:tabs><w:tab w:val="clear" w:pos="4513"/><w:tab w:val="clear" w:pos="9026"/>' +
      '<w:tab w:val="left" w:leader="dot" w:pos="2800"/><w:tab w:val="left" w:pos="3100"/>' +
      '<w:tab w:val="left" w:leader="dot" w:pos="5900"/><w:tab w:val="left" w:pos="6200"/>' +
      '<w:tab w:val="left" w:leader="dot" w:pos="9000"/></w:tabs><w:spacing w:before="0" w:after="60"/><w:jc w:val="left"/></w:pPr>' +
      t("Testator ") + tab + tab + t("Witness ") + tab + tab + t("Witness ") + tab + "</w:p>" +
      '<w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/>' + rPr + "</w:pPr>" +
      t("Page ") + field("PAGE") + t(" of ") + field("NUMPAGES") + "</w:p>";
    return packageXml(body, false);
  }

  /* ---------- HTML preview ---------- */

  function runHtml(r) {
    var s = esc(r.text);
    if (r.highlight) s = "<mark>" + s + "</mark>";
    if (r.bold) s = "<strong>" + s + "</strong>";
    return s;
  }

  function roman(n) {
    var map = [[10, "x"], [9, "ix"], [5, "v"], [4, "iv"], [1, "i"]], out = "";
    map.forEach(function (p) { while (n >= p[0]) { out += p[1]; n -= p[0]; } });
    return out;
  }

  function toHtml(blocks, startAt) {
    var n = (startAt || 1) - 1, a = 0, i = 0;
    return blocks.map(function (b) {
      var inner = (b.runs || []).map(runHtml).join("");
      switch (b.type) {
        case "title": case "title2": return '<p class="w-' + b.type + '">' + inner + "</p>";
        case "clause": n++; a = 0; i = 0; return '<p class="w-clause"><span class="w-num">' + n + "</span>" + inner + "</p>";
        case "text": return '<p class="w-text">' + inner + "</p>";
        case "sub": a++; i = 0; return '<p class="w-sub"><span class="w-num">(' + String.fromCharCode(96 + ((a - 1) % 26) + 1) + ")</span>" + inner + "</p>";
        case "sub2": i++; return '<p class="w-sub2"><span class="w-num">(' + roman(i) + ")</span>" + inner + "</p>";
        case "dated": return '<p class="w-dated">' + inner + "</p>";
        case "execution":
          var wit = function (k) {
            return '<div class="w-line"></div><p>Signature of witness ' + k + "</p><p>Full name: ……………………</p><p>Address: ………………………</p><p>Occupation: …………………</p>";
          };
          return '<div class="w-exec"><div>' + b.attest.map(function (runs) { return "<p>" + runs.map(runHtml).join("") + "</p>"; }).join("") +
            '</div><div><div class="w-line"></div><p>Signature of testator</p></div><div>' + wit(1) + "</div><div>" + wit(2) + "</div></div>";
        default: return '<p class="w-body">' + inner + "</p>";
      }
    }).join("\n");
  }

  return {
    fieldNames: fieldNames,
    unfilledCount: unfilledCount,
    clauseBlocks: clauseBlocks,
    buildBlocks: buildBlocks,
    toOoxml: toOoxml,
    footerOoxml: footerOoxml,
    toHtml: toHtml,
  };
});
