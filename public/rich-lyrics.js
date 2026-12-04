// Formatted lyrics: colours, bold/underline, repeat brackets (×N) and icons, kept as a small, safe subset of HTML.
// Songs keep plain `lyrics` too (search, copy, Word export); `lyricsHtml` holds the formatted version when there is one.
//
// Allowed markup (everything else is dropped by clean()):
//   <div>line</div>                         one line ( <div><br></div> is an empty line )
//   <span class="c-blue">…</span>           colour: c-blue, c-pink, c-green, c-red, c-purple, c-orange
//   <b> <u> <i>                             bold, underline, italic
//   <div class="rep" data-x="2">…</div>     bracket around several lines, sung N times
//   <span class="x">×2</span>               repeat count on a single line

export const COLORS = [
  { name: "blue", label: "Blue", hex: "#0070c0" },
  { name: "pink", label: "Pink", hex: "#d86dcb" },
  { name: "green", label: "Green", hex: "#3a7c22" },
  { name: "red", label: "Red", hex: "#c00000" },
  { name: "purple", label: "Purple", hex: "#7030a0" },
  { name: "orange", label: "Orange", hex: "#e97132" },
];
export const ICONS = [
  { text: "♫ ♫ ♫ ♫ ♫", label: "Music break" },
  { text: "👏", label: "Clap" },
  { text: "🚹", label: "Men" },
  { text: "🚺", label: "Women" },
  { text: "⬆️", label: "Up" },
  { text: "🎤", label: "Solo" },
];
const COLOR_NAMES = new Set(COLORS.map(c => c.name));

function hexOf(value) {
  const v = String(value || "").trim().toLowerCase();
  if (/^#[0-9a-f]{6}$/.test(v)) return v;
  if (/^#[0-9a-f]{3}$/.test(v)) return "#" + [...v.slice(1)].map(c => c + c).join("");
  const m = v.match(/^rgba?\((\d+),\s*(\d+),\s*(\d+)/);
  return m ? "#" + m.slice(1, 4).map(n => (+n).toString(16).padStart(2, "0")).join("") : "";
}
/** Palette name for a colour picked in the editor (execCommand gives <font color> or a style colour). */
function colorName(value) {
  const hex = hexOf(value);
  const hit = COLORS.find(c => c.hex === hex);
  return hit ? hit.name : "";
}

const repCount = v => { const n = parseInt(v, 10); return n >= 2 && n <= 99 ? n : 0; };

/** Returns safe HTML: only the markup listed above, with every line in its own <div>. */
export function clean(html) {
  const src = document.createElement("template");
  src.innerHTML = String(html || "");
  const out = document.createElement("div");
  let line = null;                       // the <div> currently collecting inline content
  const lineIn = parent => { if (!line || line.parentNode !== parent) { line = document.createElement("div"); parent.appendChild(line); } return line; };
  const endLine = () => { line = null; };

  function inline(node, target) {
    for (const n of [...node.childNodes]) {
      if (n.nodeType === 3) { if (n.data) target.appendChild(document.createTextNode(n.data.replace(/ /g, " "))); continue; }
      if (n.nodeType !== 1) continue;
      const tag = n.tagName;
      if (tag === "BR") { target.appendChild(document.createElement("br")); continue; }
      let el = null;
      if (tag === "B" || tag === "STRONG") el = document.createElement("b");
      else if (tag === "I" || tag === "EM") el = document.createElement("i");
      else if (tag === "U") el = document.createElement("u");
      else if (tag === "SPAN" && n.classList.contains("x")) {
        const x = document.createElement("span"); x.className = "x";
        x.textContent = "×" + (repCount(String(n.textContent).replace(/\D/g, "")) || 2);
        target.appendChild(x); continue;
      } else {
        const c = [...(n.classList || [])].map(k => k.replace(/^c-/, "")).find(k => COLOR_NAMES.has(k))
          || colorName(n.getAttribute("color")) || colorName(n.style && n.style.color);
        if (c) { el = document.createElement("span"); el.className = "c-" + c; }
        if (n.style && /bold|[6-9]00/.test(n.style.fontWeight)) { const b = document.createElement("b"); (el || target).appendChild(b); inline(n, b); if (el) target.appendChild(el); continue; }
        if (n.style && /underline/.test(n.style.textDecoration || n.style.textDecorationLine)) { const u = document.createElement("u"); (el || target).appendChild(u); inline(n, u); if (el) target.appendChild(el); continue; }
      }
      if (el) { inline(n, el); if (el.childNodes.length) target.appendChild(el); }
      else inline(n, target);              // unknown wrapper: keep its text only
    }
  }

  function blocks(node, parent) {
    for (const n of [...node.childNodes]) {
      const isBlock = n.nodeType === 1 && /^(DIV|P|LI|H[1-6]|UL|OL|BLOCKQUOTE|SECTION)$/.test(n.tagName);
      if (!isBlock) {
        if (n.nodeType === 1 && n.tagName === "BR") { const l = lineIn(parent); l.appendChild(document.createElement("br")); endLine(); continue; }
        if (n.nodeType === 3 && /\n/.test(n.data)) {   // plain text with newlines
          n.data.split("\n").forEach((part, i) => { if (i) endLine(); const l = lineIn(parent); if (part) l.appendChild(document.createTextNode(part)); });
          continue;
        }
        const holder = document.createElement("div"); holder.appendChild(n.cloneNode(true));
        inline(holder, lineIn(parent));
        continue;
      }
      endLine();
      const x = n.classList.contains("rep") ? repCount(n.dataset.x) : 0;
      if (x) {
        const rep = document.createElement("div"); rep.className = "rep"; rep.dataset.x = String(x);
        parent.appendChild(rep); blocks(n, rep); endLine();
        if (!rep.childNodes.length) rep.remove();
      } else if ([...n.children].some(c => /^(DIV|P|LI|UL|OL)$/.test(c.tagName))) {
        blocks(n, parent); endLine();
      } else {
        const l = document.createElement("div"); parent.appendChild(l); inline(n, l); endLine();
      }
    }
  }
  blocks(src.content, out);
  // Every line ends up a <div>; an empty one holds a <br> so it keeps its height. Drop trailing <br>s after text.
  out.querySelectorAll("div:not(.rep)").forEach(d => {
    while (d.lastChild && d.lastChild.nodeName === "BR" && d.childNodes.length > 1) d.lastChild.remove();
    if (!d.textContent.trim() && !d.querySelector("br")) { d.textContent = ""; d.appendChild(document.createElement("br")); }
  });
  // No more than one empty line in a row, none at the start or end.
  const isEmpty = d => d && d.nodeName === "DIV" && !d.classList.contains("rep") && !d.textContent.trim();
  [...out.querySelectorAll("div")].forEach(d => { if (isEmpty(d) && isEmpty(d.previousElementSibling)) d.remove(); });
  while (isEmpty(out.firstElementChild)) out.firstElementChild.remove();
  while (isEmpty(out.lastElementChild)) out.lastElementChild.remove();
  return out.innerHTML;
}

/** Plain text of formatted lyrics: one line per line, "(×N)" after a repeated group. */
export function toPlain(html) {
  const box = document.createElement("div");
  box.innerHTML = clean(html);
  const lines = [];
  const walk = parent => {
    for (const d of parent.children) {
      if (d.classList.contains("rep")) { walk(d); if (lines.length) lines[lines.length - 1] += ` (×${d.dataset.x})`; }
      else lines.push(d.textContent.replace(/\s+$/, ""));
    }
  };
  walk(box);
  return lines.join("\n").replace(/\n{3,}/g, "\n\n").trim();
}

/** Formatted HTML for plain lyrics (each line a <div>), used to start editing songs that have no formatting yet. */
export function fromPlain(text) {
  const box = document.createElement("div");
  for (const line of String(text || "").replace(/\r\n?/g, "\n").split("\n")) {
    const d = document.createElement("div");
    if (line) d.textContent = line; else d.appendChild(document.createElement("br"));
    box.appendChild(d);
  }
  return box.innerHTML;
}

/** True when the HTML has formatting that plain text would lose. */
export function hasFormatting(html) {
  return /<(b|i|u)>|class="(c-|rep|x)/.test(clean(html));
}

// ---------- Editor ----------

/** Toolbar markup for the editor. */
export function toolbarHTML() {
  return `<div class="rt-bar" role="toolbar" aria-label="Lyrics formatting">
    <div class="rt-group">
      <button type="button" class="rt-color rt-none" data-rt="color" data-color="" aria-label="No colour" title="No colour"></button>
      ${COLORS.map(c => `<button type="button" class="rt-color" style="--dot:var(--c-${c.name})" data-rt="color" data-color="${c.name}" aria-label="${c.label}" title="${c.label}"></button>`).join("")}
    </div>
    <div class="rt-group">
      <button type="button" data-rt="bold" aria-label="Bold" title="Bold"><b>B</b></button>
      <button type="button" data-rt="underline" aria-label="Underline" title="Underline"><u>U</u></button>
    </div>
    <div class="rt-group">
      <button type="button" class="rt-wide" data-rt="rep" title="Bracket the selected lines and sing them N times">[ ×N</button>
      <button type="button" class="rt-wide" data-rt="x" title="Add a repeat count to this line">×N</button>
    </div>
    <div class="rt-group">
      ${ICONS.map(i => `<button type="button" data-rt="icon" data-text="${i.text}" aria-label="${i.label}" title="${i.label}">${i.text.split(" ")[0]}</button>`).join("")}
    </div>
  </div>`;
}

/** Wires a toolbar to a contenteditable editor. */
export function attachEditor(editor, bar) {
  let saved = null;
  const keep = () => {
    const sel = getSelection();
    if (sel.rangeCount && editor.contains(sel.getRangeAt(0).commonAncestorContainer)) saved = sel.getRangeAt(0).cloneRange();
  };
  const restore = () => {
    editor.focus();
    if (saved) { const sel = getSelection(); sel.removeAllRanges(); sel.addRange(saved); }
  };
  document.addEventListener("selectionchange", keep);
  // Keep the selection when a toolbar button is pressed.
  bar.addEventListener("mousedown", e => { if (e.target.closest("button")) e.preventDefault(); });

  // Paste as plain text, so styles from other apps don't come along.
  editor.addEventListener("paste", e => {
    e.preventDefault();
    const text = (e.clipboardData || window.clipboardData).getData("text/plain");
    document.execCommand("insertText", false, text);
  });

  /** The top-level line <div>s (inside repeat blocks too) touched by the selection. */
  const selectedLines = () => {
    const sel = getSelection();
    if (!sel.rangeCount) return [];
    const r = sel.getRangeAt(0);
    const lineOf = node => {
      let n = node.nodeType === 1 ? node : node.parentNode;
      while (n && n !== editor) {
        if (n.nodeName === "DIV" && !n.classList.contains("rep")) return n;
        n = n.parentNode;
      }
      return null;
    };
    const all = [...editor.querySelectorAll("div:not(.rep)")];
    const a = lineOf(r.startContainer), b = lineOf(r.endContainer);
    if (!a || !b) return [];
    return all.slice(all.indexOf(a), all.indexOf(b) + 1);
  };

  const normalize = () => {
    // Make sure plain text typed into an empty editor sits inside a line <div>.
    if (editor.firstChild && editor.firstChild.nodeType === 3) document.execCommand("formatBlock", false, "div");
  };

  bar.addEventListener("click", e => {
    const btn = e.target.closest("[data-rt]");
    if (!btn) return;
    restore();
    normalize();
    document.execCommand("styleWithCSS", false, false);
    const kind = btn.dataset.rt;
    if (kind === "color") {
      const c = COLORS.find(x => x.name === btn.dataset.color);
      document.execCommand("foreColor", false, c ? c.hex : "#000001");   // #000001 = no colour (clean() drops it)
    } else if (kind === "bold" || kind === "underline") {
      document.execCommand(kind);
    } else if (kind === "icon") {
      document.execCommand("insertText", false, btn.dataset.text + " ");
    } else if (kind === "x") {
      const lines = selectedLines();
      const line = lines[lines.length - 1];
      if (!line) return;
      const old = line.querySelector(".x");
      const n = prompt("Sing this line how many times? (leave empty to remove the count)", old ? old.textContent.replace(/\D/g, "") : "2");
      if (n === null) return;
      if (old) old.remove();
      const count = repCount(n);
      if (count) {
        line.querySelector("br:last-child")?.remove();
        const x = document.createElement("span"); x.className = "x"; x.contentEditable = "false"; x.textContent = "×" + count;
        line.append(" ", x);
      }
    } else if (kind === "rep") {
      const lines = selectedLines();
      if (!lines.length) return;
      const inside = lines[0].closest(".rep");
      if (inside && lines.every(l => l.closest(".rep") === inside)) {
        const n = prompt("Sing these lines how many times? (leave empty to remove the bracket)", inside.dataset.x);
        if (n === null) return;
        const count = repCount(n);
        if (count) inside.dataset.x = String(count);
        else inside.replaceWith(...inside.childNodes);
      } else {
        const n = prompt("Sing the selected lines how many times?", "2");
        const count = repCount(n);
        if (!count) return;
        // Lift lines out of any brackets they're in, then wrap them together.
        const rep = document.createElement("div"); rep.className = "rep"; rep.dataset.x = String(count);
        lines[0].before(rep);
        for (const l of lines) rep.appendChild(l);
        editor.querySelectorAll(".rep").forEach(r => { if (!r.children.length) r.remove(); });
      }
    }
    editor.dispatchEvent(new Event("input", { bubbles: true }));
    keep();
  });

  return () => document.removeEventListener("selectionchange", keep);
}
