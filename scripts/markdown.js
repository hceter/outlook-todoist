// Turns the HTML of an email into the Markdown that Todoist displays, so the task keeps the
// mail's layout: paragraphs, headings, bold/italic, lists, links, quotes and simple tables.
// The HTML is only parsed (DOMParser runs no scripts and loads nothing) and only text comes out.

// Private-use characters that stand for layout until the final pass.
const MD_LINE = ""; // at least a line break
const MD_PARA = ""; // a blank line
const MD_INDENT = ""; // one level of list indent
const MD_MARKS = {
  bold: { open: "", close: "", text: "**" },
  italic: { open: "", close: "", text: "_" },
  strike: { open: "", close: "", text: "~~" },
};

const MD_SKIP = /^(HEAD|STYLE|SCRIPT|TITLE|META|LINK|NOSCRIPT|TEMPLATE|SVG|IMG|XML)$/;
const MD_BLOCK =
  /^(ADDRESS|ARTICLE|ASIDE|CENTER|DIV|DL|DT|DD|FIGURE|FOOTER|FORM|HEADER|MAIN|NAV|P|PRE|SECTION)$/;

function htmlToMarkdown(html) {
  const doc = new DOMParser().parseFromString(html, "text/html");
  return mdFinish(mdChildren(doc.body || doc.documentElement, {}));
}

function mdChildren(node, ctx) {
  let out = "";
  node.childNodes.forEach((child) => (out += mdNode(child, ctx)));
  return out;
}

function mdNode(node, ctx) {
  if (node.nodeType === Node.TEXT_NODE) {
    const text = node.nodeValue.replace(/[­͏​-‍⁠﻿-]/g, "");
    // non-breaking spaces are kept for now: they mark intentionally blank lines
    return ctx.pre ? text.replace(/\r\n?/g, "\n") : text.replace(/[ \t\r\n\f]+/g, " ");
  }
  if (node.nodeType !== Node.ELEMENT_NODE) return "";

  const tag = node.tagName.toUpperCase();
  const style = (node.getAttribute("style") || "").toLowerCase();
  if (MD_SKIP.test(tag)) return "";
  if (node.hasAttribute("hidden") || /display\s*:\s*none|visibility\s*:\s*hidden/.test(style)) return "";
  if (/mso-list\s*:\s*ignore/.test(style)) return ""; // Word's typed-in bullet, redone below

  if (tag === "BR") return "\n";
  if (tag === "HR") return MD_PARA + "---" + MD_PARA;
  if (tag === "UL" || tag === "OL") return mdList(node, ctx);
  if (tag === "TABLE") return mdTable(node, ctx);
  if (tag === "A") return mdLink(node, ctx, style);
  if (/^H[1-6]$/.test(tag)) return mdHeading(node, ctx, Number(tag[1]));

  if (tag === "BLOCKQUOTE") {
    const inner = mdResolve(mdChildren(node, ctx)).trim();
    if (!inner) return "";
    return MD_PARA + inner.split("\n").map((line) => "> " + line).join("\n") + MD_PARA;
  }

  const wanted = [];
  if (tag === "B" || tag === "STRONG" || /font-weight\s*:\s*(bold|[6-9]00)/.test(style)) wanted.push("bold");
  if (tag === "I" || tag === "EM" || /font-style\s*:\s*italic/.test(style)) wanted.push("italic");
  if (tag === "S" || tag === "STRIKE" || tag === "DEL" || /line-through/.test(style)) wanted.push("strike");
  const marks = wanted.filter((m) => !ctx[m]); // don't mark what is already marked
  const inside = Object.assign({}, ctx);
  marks.forEach((m) => (inside[m] = true));
  if (tag === "PRE") inside.pre = true;

  let out = mdChildren(node, inside);
  marks.forEach((m) => (out = mdWrap(out, MD_MARKS[m])));

  if (tag === "LI") return MD_LINE + "- " + out + MD_LINE; // a stray item outside a list
  if (!MD_BLOCK.test(tag)) return out;

  const cls = node.getAttribute("class") || "";
  const wordList = mdWordListItem(node, cls, style, out);
  if (wordList !== null) return wordList;

  if (mdIsBlank(out)) return /[\n ]/.test(out) ? MD_PARA : "";
  // Outlook and Word write one <p> per line with no spacing; other mail spaces its paragraphs.
  const spaced = tag === "P" && !/Mso/.test(cls) && !/margin(-bottom)?\s*:\s*0(?![.\d])/.test(style);
  const gap = spaced || tag === "PRE" ? MD_PARA : MD_LINE;
  return gap + out + gap;
}

function mdIsBlank(text) {
  return !text.replace(/[\s-]/g, "");
}

// Put a marker round each line of text, keeping the surrounding spaces outside it.
function mdWrap(text, mark) {
  return text
    .split(/([\n]+)/)
    .map((part, i) => {
      if (i % 2 || mdIsBlank(part)) return part;
      const m = part.match(/^(\s*)([\s\S]*?)(\s*)$/);
      return m[1] + mark.open + m[2] + mark.close + m[3];
    })
    .join("");
}

function mdOneLine(text) {
  return mdResolve(text).replace(/\s*\n\s*/g, " ").trim();
}

function mdHeading(node, ctx, level) {
  // headings are bold already; Todoist only styles two levels, deeper ones become bold text
  const text = mdOneLine(mdChildren(node, Object.assign({}, ctx, { bold: true })));
  if (!text) return "";
  const line = level <= 2 ? "#".repeat(level) + " " + text : mdWrap(text, MD_MARKS.bold);
  return MD_PARA + line + MD_PARA;
}

function mdLink(node, ctx, style) {
  const href = (node.getAttribute("href") || "").trim();
  const inner = mdChildren(node, ctx);
  if (!/^(https?|mailto):/i.test(href)) return inner;
  const label = mdOneLine(inner).replace(/\[/g, "(").replace(/\]/g, ")");
  if (!label) return ""; // a linked image or an empty anchor
  const plain = label.replace(/[-]/g, "").trim();
  const bare = (url) => url.replace(/^(mailto:|https?:\/\/)/i, "").replace(/\/$/, "").toLowerCase();
  const lead = /^\s/.test(inner) ? " " : "";
  const tail = /\s$/.test(inner) ? " " : "";
  if (bare(plain) === bare(href)) return lead + plain + tail;
  const url = href.replace(/\s/g, "%20").replace(/\(/g, "%28").replace(/\)/g, "%29");
  return lead + "[" + label + "](" + url + ")" + tail;
}

// One list line; any further lines of the item (including nested lists) are indented under it.
function mdItem(marker, content) {
  const lines = mdResolve(content).trim().split("\n").filter((line) => line.trim());
  if (!lines.length) return "";
  return lines.map((line, i) => (i ? MD_INDENT + line : marker + line)).join("\n");
}

function mdList(node, ctx) {
  const ordered = node.tagName.toUpperCase() === "OL";
  let number = parseInt(node.getAttribute("start"), 10) || 1;
  const items = [];
  node.childNodes.forEach((child) => {
    if (child.nodeType !== Node.ELEMENT_NODE) return;
    const tag = child.tagName.toUpperCase();
    if (tag === "UL" || tag === "OL") {
      // a list nested directly in a list, as Outlook writes it
      const nested = mdResolve(mdList(child, ctx)).trim();
      if (nested) items.push(nested.split("\n").map((line) => MD_INDENT + line).join("\n"));
      return;
    }
    const content = tag === "LI" ? mdChildren(child, ctx) : mdNode(child, ctx);
    const item = mdItem(ordered ? number + ". " : "- ", content);
    if (item) {
      items.push(item);
      number++;
    }
  });
  if (!items.length) return "";
  return MD_LINE + items.join("\n") + MD_LINE;
}

// Word and classic Outlook don't use <ul>: a list line is a paragraph with an mso-list style
// (or an MsoListParagraph class) and the bullet typed in as text. Returns null if it isn't one.
function mdWordListItem(node, cls, style, rendered) {
  const isList = /mso-list\s*:\s*l\d/.test(style);
  if (!isList && !/MsoList/.test(cls)) return null;
  let marker = "";
  node.querySelectorAll("[style]").forEach((el) => {
    if (/mso-list\s*:\s*ignore/i.test(el.getAttribute("style"))) marker += el.textContent;
  });
  marker = marker.trim();
  let content = rendered;
  if (!marker) {
    // the styles can be stripped, leaving just the bullet character and its padding
    const typed = /^(\s*)([·•§o]|\d{1,3}[.)])(?= |\s{2})\s*/;
    const found = content.match(typed);
    if (found) {
      marker = found[2];
      content = content.slice(found[0].length);
    } else if (!isList) {
      return null;
    }
  }
  const prefix = /^(\d+|[a-z]{1,4})[.)]$/i.test(marker) ? marker.replace(")", ".") + " " : "- ";
  const level = Number((style.match(/level(\d)/) || [])[1] || 1);
  const item = mdItem(prefix, content);
  if (!item) return "";
  const indent = MD_INDENT.repeat(level - 1);
  return MD_LINE + item.split("\n").map((line) => indent + line).join("\n") + MD_LINE;
}

// Todoist has no tables. A small grid of short values becomes "a | b | c" rows; anything else
// (mail layout, signatures) is read cell by cell.
function mdTable(table, ctx) {
  const rows = Array.from(table.rows).map((row) => Array.from(row.cells).map((cell) => mdChildren(cell, ctx)));
  const isGrid =
    !table.querySelector("table") &&
    rows.filter((cells) => cells.filter((c) => !mdIsBlank(c)).length > 1).length > 1 &&
    rows.every((cells) =>
      cells.every((c) => {
        const text = mdResolve(c).trim();
        return !text.includes("\n") && text.length <= 80;
      })
    );
  const lines = rows.map((cells) => {
    if (!isGrid) return cells.map((c) => MD_LINE + c + MD_LINE).join("");
    const values = cells.map(mdOneLine);
    return values.some((v) => v) ? values.join(" | ") : "";
  });
  const caption = table.caption ? MD_LINE + mdChildren(table.caption, ctx) : "";
  return MD_PARA + caption + MD_LINE + lines.filter((l) => l).join(MD_LINE) + MD_PARA;
}

// Collapse each run of breaks to one newline, or to a blank line, whichever is the most asked for.
function mdResolve(text) {
  return text.replace(/[ \t ]*(?:[\n][ \t ]*)+/g, (run) => {
    const breaks = run.split("\n").length - 1;
    return run.includes(MD_PARA) || breaks > 1 ? "\n\n" : "\n";
  });
}

function mdFinish(text) {
  let out = mdResolve(text).replace(/ /g, " ");
  // join runs that mail software split apart: "**Hel****lo**" becomes "**Hello**"
  Object.values(MD_MARKS).forEach((m) => {
    out = out.replace(new RegExp(m.close + "([ \\t]*)" + m.open, "g"), "$1");
  });
  Object.values(MD_MARKS).forEach((m) => {
    out = out.split(m.open).join(m.text).split(m.close).join(m.text);
  });
  return out
    .split("\n")
    .map((line) => line.replace(/[ \t]+/g, " ").trim())
    .join("\n")
    .split(MD_INDENT)
    .join("    ")
    .replace(/\n{3,}/g, "\n\n")
    .replace(/^\n+|\s+$/g, "");
}
