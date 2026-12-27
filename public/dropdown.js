// The house dropdown, Josiah's rule for all his projects (Dec 19, 2026): the box and its open list are one unit, never the
// browser's or Windows' own list. While nothing is chosen the box reads the field's name; once something is, the name goes
// small into its top left corner, and what is chosen leaves the list.
//
// Nothing has to call this. Every page of the hub loads it (ui/core.js, ui/native/wire.js), and what a view puts on its page
// becomes the house dropdown by itself. The element stays where it is, as the box: .value, .options, disabled, hidden, focus,
// "input" and "change" are the browser's own.
//
//   <select>                       pick one. An <optgroup> is a heading. An <option value=""> without words is "nothing chosen".
//   <input list> and <datalist>    pick one or type your own. Everything shows when it opens; typing narrows it.
//                                  Enter takes the one picked out with the arrows; with none it goes on to the form, as typed.
//   data-name="Model"              on either, or on any text box: the field's name, as above
//   data-note="3 days ago"         on an <option>: more about it, dimmer, after it. Its title is its hover text.
//   data-words="docs\"             on an <option> of a <datalist>: what the list reads in place of the value, for a long path. Typing finds either.
//   data-stay                      on an <option> of a <datalist>: choosing it leaves the list open, for one that then has others
//
// Options may change at any time, also while the list is open. The box has aria-expanded="true" while it is.
// .github/dropdowns/check.mjs turns away any other kind, and test.mjs beside it tries this one in a browser.

const CHEVRON = `url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 16 16' fill='none' stroke='%23a0a0a8' stroke-width='1.6' stroke-linecap='round' stroke-linejoin='round'%3E%3Cpath d='M4 6l4 4 4-4'/%3E%3C/svg%3E")`;
const CHEVRON_UP = CHEVRON.replace("M4 6l4 4 4-4", "M4 10l4-4 4 4");
const CSS = `
/* As big as the page has its text, unless it says nothing. */
:where(.dropdown, .named > :is(input, textarea)) { font: 13px/17px "DM Sans", system-ui, sans-serif; }
.dropdown.dropdown.dropdown, .named.named.named > :is(input, textarea) { box-sizing: border-box; min-height: 28px; margin: 0; padding: 3px 9px !important; color: var(--ink, #e8e8ea);
  background-color: var(--bg, #18181b) !important; border: 1px solid var(--line, #3a3a40); border-radius: var(--round, 8px); text-overflow: ellipsis; }
:is(.dropdown.dropdown.dropdown, .named.named.named > :is(input, textarea)):is(:hover:enabled, :focus) { border-color: var(--accent, #d97757); outline: none; }
:is(.dropdown.dropdown.dropdown, .named.named.named > :is(input, textarea)):disabled { opacity: .55; cursor: default; }
.dropdown.dropdown.dropdown.dropdown { appearance: none; padding-right: 26px !important; background-image: ${CHEVRON} !important; background-repeat: no-repeat; background-position: right 8px center; background-size: 13px; }
select.dropdown.dropdown.dropdown:enabled { cursor: pointer; }
.dropdown.dropdown.dropdown::-webkit-calendar-picker-indicator { display: none !important; }
.dropdown.dropdown.dropdown.dropdown[aria-expanded="true"] { background-image: ${CHEVRON_UP} !important; border-color: var(--accent, #d97757); border-radius: var(--round, 8px) var(--round, 8px) 0 0; }
.dropdown.dropdown.dropdown.dropdown[aria-expanded="true"].above { border-radius: 0 0 var(--round, 8px) var(--round, 8px); }

.named.named.named { position: relative; display: inline-flex; min-width: 0; max-width: 100%; vertical-align: middle; }
.named.named.named > :is(select, input, textarea) { flex: 1; width: 100%; min-width: 0; min-height: 34px; padding-top: 14px !important; padding-bottom: 2px !important; }
.named.named.named > .field-name { position: absolute; left: 10px; top: 8px; transform: translateY(-50%); max-width: calc(100% - 36px); overflow: hidden; white-space: nowrap; text-overflow: ellipsis;
  font: 11px/13px "DM Sans", system-ui, sans-serif; color: var(--ink, #e8e8ea); opacity: .62; pointer-events: none; transition: top .15s ease-out, font-size .15s ease-out; }
/* Nothing chosen, and nothing being typed. */
.named.named.named:has(> select option:checked:empty, > select:empty, > :is(input, textarea):placeholder-shown:not(:focus)) > .field-name { top: 17px; font-size: 13px; line-height: 17px; }
.named.named.named > :is(input, textarea):not(:focus)::placeholder { color: transparent; }
.named.named.named:not(:has(> :is(select, input, textarea):not([hidden]))) { display: none; }

.dropdown-list.dropdown-list { all: unset; position: fixed; inset: auto; z-index: 2000000000; box-sizing: border-box; display: block; overflow: hidden auto; overscroll-behavior: contain; padding: 3px 0;
  color: var(--ink, #e8e8ea); background: var(--bg, #18181b); border: 1px solid var(--accent, #d97757); border-top-color: var(--line, #3a3a40); border-radius: 0 0 var(--round, 8px) var(--round, 8px); box-shadow: 0 8px 22px #0009;
  font: 13px/18px "DM Sans", system-ui, sans-serif; user-select: none; cursor: default; animation: dropdown-in .15s ease-out; }
.dropdown-list.dropdown-list.above { border-color: var(--accent, #d97757); border-bottom-color: var(--line, #3a3a40); border-radius: var(--round, 8px) var(--round, 8px) 0 0; box-shadow: 0 -8px 22px #0009; }
.dropdown-list.dropdown-list.wider { border-top-right-radius: var(--round, 8px); border-bottom-right-radius: var(--round, 8px); }
.dropdown-list.dropdown-list > * { all: unset; display: block; box-sizing: border-box; width: 100%; padding: 4px 9px; overflow-wrap: anywhere; }
.dropdown-list.dropdown-list > [role="option"] { cursor: pointer; }
.dropdown-list.dropdown-list > [role="option"].at { background: color-mix(in srgb, var(--accent, #d97757) 24%, transparent); }
.dropdown-list.dropdown-list > [aria-disabled="true"] { opacity: .45; cursor: default; }
.dropdown-list.dropdown-list > .none { font-style: italic; opacity: .7; }
.dropdown-list.dropdown-list > .heading { padding-top: 7px; font-size: 11px; line-height: 14px; font-weight: 600; opacity: .62; }
.dropdown-list.dropdown-list > .in { padding-left: 17px; }
.dropdown-list.dropdown-list small { all: unset; margin-left: 8px; font-size: 12px; opacity: .62; }
body.touch :is(.dropdown.dropdown.dropdown, .named.named.named > :is(select, input, textarea)) { min-height: 40px; }
body.touch .named.named.named > .field-name { top: 10px; }
body.touch .named.named.named:has(> select option:checked:empty, > select:empty, > :is(input, textarea):placeholder-shown:not(:focus)) > .field-name { top: 20px; }
body.touch .dropdown-list.dropdown-list > [role="option"] { padding-block: 11px; }
@keyframes dropdown-in { from { opacity: 0; } }
@media (prefers-reduced-motion: reduce) { .dropdown-list.dropdown-list { animation: none; } .named.named.named > .field-name { transition: none; } }
`;

const DROPS = "select:not([multiple]), input[list]", NAMED = ":is(select, input, textarea)[data-name]";
const HIGH = 320; // the most the list takes, when there is room
const lists = new WeakMap(); // input -> the id of its <datalist>. The attribute itself would bring up the browser's own list.
let open = null; // { box, list, rows: [{ option, el }], at, typed, wanted, from }

// ---------- what is on the page ----------
function take(box) {
  if (box.matches("input[list]")) {
    lists.set(box, box.getAttribute("list"));
    box.removeAttribute("list");
    box.autocomplete = "off"; // nor the browser's list of what was typed before
    box.setAttribute("role", "combobox");
  }
  if ((box.matches("select:not([multiple])") && box.size < 2) || lists.has(box)) {
    if (!box.classList.contains("dropdown")) {
      box.classList.add("dropdown");
      box.setAttribute("aria-expanded", "false");
      box.showPicker = () => show(box);
    }
  }
  if (box.dataset.name && !box.parentElement?.classList.contains("named")) {
    if (box.matches("input, textarea") && !box.placeholder) box.placeholder = " "; // or CSS cannot tell that it is empty
    if (!box.hasAttribute("aria-label")) box.setAttribute("aria-label", box.dataset.name);
    const focused = document.activeElement === box, frame = document.createElement("span"), name = document.createElement("span");
    frame.className = "named";
    name.className = "field-name";
    name.setAttribute("aria-hidden", "true");
    name.textContent = box.dataset.name;
    box.replaceWith(frame);
    frame.append(box, name);
    if (focused) box.focus({ preventScroll: true });
  } else if (box.dataset.name) {
    const name = box.parentElement.querySelector(":scope > .field-name");
    if (name.textContent !== box.dataset.name) name.textContent = box.dataset.name;
  }
}
function look(node) {
  if (node.nodeType !== 1 || node.closest(".xterm")) return; // a terminal's rows change all the time
  if (node.matches(DROPS) || node.matches(NAMED)) take(node);
  for (const box of node.querySelectorAll(`${DROPS}, ${NAMED}`)) take(box);
}

// ---------- the list ----------
const datalist = (box) => document.getElementById(lists.get(box));
const sourceOf = (box) => (box.matches("select") ? box : datalist(box));

// Everything to choose from now, with its headings. Of a text box: all of it, or what fits the text that is being typed.
function choices(box, typed) {
  const source = sourceOf(box), select = source === box, want = typed ? box.value.trim().toLowerCase() : "", found = [];
  for (const option of source?.options ?? []) {
    if (option.hidden || (select ? option.selected : option.value === box.value)) continue; // what is chosen leaves the list
    const words = select ? option.text : option.dataset.words ?? option.value;
    const note = option.dataset.note ?? (select || option.label === option.value ? "" : option.label);
    const texts = [words, option.value, note].map((text) => text.toLowerCase());
    if (want && !texts.some((text) => text.includes(want))) continue;
    const group = option.parentElement.matches("optgroup") ? option.parentElement : null;
    found.push({ option, words, note, group, off: option.disabled || !!group?.disabled, first: texts[0].startsWith(want) || texts[1].startsWith(want) });
  }
  // What starts with the text comes before what only has it somewhere.
  return want ? [...found.filter((f) => f.first), ...found.filter((f) => !f.first)] : found;
}

function draw() {
  const { box, list, typed } = open;
  const was = open.rows[open.at]?.option, found = choices(box, typed);
  if (!found.length) { close(); return wait(box, typed); }
  const parts = [];
  let group = null;
  open.rows = found.map(({ option, words, note, group: its, off }, i) => {
    if (its && its !== group) parts.push(Object.assign(document.createElement("div"), { className: "heading", textContent: its.label }));
    group = its;
    const el = document.createElement("div");
    el.id = `${list.id}-${i}`;
    el.setAttribute("role", "option");
    if (off) el.setAttribute("aria-disabled", "true");
    if (its) el.className = "in";
    if (words) el.textContent = words;
    else { el.textContent = "No value"; el.classList.add("none"); }
    if (note) el.append(Object.assign(document.createElement("small"), { textContent: note }));
    if (option.title || option.dataset.words) el.title = option.title || option.value;
    parts.push(el);
    return { option, el, off };
  });
  list.replaceChildren(...parts);
  open.at = -1;
  open.chosen = box.value;
  const same = was ? open.rows.findIndex((r) => r.option === was) : -1;
  mark(same >= 0 || !was || box.matches("select") ? same : open.rows.findIndex((r) => r.option.value === was.value)); // a view may write its <datalist> anew
  place();
}

function mark(i, scroll = true) {
  open.rows[open.at]?.el.classList.remove("at");
  open.at = i;
  const el = open.rows[i]?.el;
  if (!el) return open.box.removeAttribute("aria-activedescendant");
  el.classList.add("at");
  open.box.setAttribute("aria-activedescendant", el.id);
  if (scroll) el.scrollIntoView({ block: "nearest" });
}

// Against the box: under it, or over it where there is more room. The list scrolls inside what there is.
function place() {
  const { box, list } = open, r = box.getBoundingClientRect(), page = document.documentElement; // not innerHeight, which pane.js has stand for the whole pane
  const width = Math.min(Math.max(r.width, 110), page.clientWidth - 8); // as wide as the box, or they are no one unit
  list.style.width = width + "px";
  list.style.left = Math.max(4, Math.min(r.left, page.clientWidth - width - 4)) + "px";
  list.classList.toggle("wider", width > r.width + 1);
  list.style.maxHeight = "none";
  const wanted = Math.min(list.offsetHeight, HIGH), under = page.clientHeight - r.bottom - 4, over = r.top - 4;
  const above = wanted > under && over > under, high = Math.min(wanted, Math.max(above ? over : under, 60));
  list.classList.toggle("above", above);
  box.classList.toggle("above", above);
  list.style.maxHeight = high + "px";
  list.style.top = (above ? r.top - high + 1 : r.bottom - 1) + "px";
  open.from = [r.x, r.y, r.width, r.height, page.clientWidth, page.clientHeight].join();
}

// While it is open: the box may be scrolled, moved, put away or given another value by its view.
function follow(mine) {
  if (open !== mine) return;
  const { box } = open, r = box.getBoundingClientRect(), page = document.documentElement;
  if (!box.isConnected || !r.width || box.disabled || r.bottom < 0 || r.top > page.clientHeight) return close();
  if (box.matches("select") && box.value !== open.chosen) draw();
  else if (open.from !== [r.x, r.y, r.width, r.height, page.clientWidth, page.clientHeight].join()) {
    const at = open.list.scrollTop;
    place();
    open.list.scrollTop = at;
  }
  requestAnimationFrame(() => follow(mine));
}

let count = 0;
let waiting = null; // { box, typed }: a text box with nothing to show just now. Its view may be fetching what fits.
function show(box, typed = false) {
  if (open?.box === box) { open.typed = typed; return draw(); }
  close();
  if (box.disabled || box.readOnly) return;
  if (!choices(box, typed).length) return wait(box, typed);
  const list = document.createElement("div");
  list.className = "dropdown-list";
  list.id = "dropdown-" + ++count;
  list.popover = "manual"; // over everything on the page, whatever cuts the box's own surroundings off
  list.dataset.flyout = ""; // and in today's hub over the windows on it (flyouts.js)
  list.setAttribute("role", "listbox");
  list.addEventListener("mousedown", (e) => e.preventDefault()); // the box keeps the keyboard
  list.addEventListener("click", (e) => {
    e.preventDefault(); // in a <label> it would be a click on the box too
    e.stopPropagation();
    const i = open?.rows.findIndex((r) => r.el.contains(e.target)) ?? -1;
    if (i >= 0) pick(i);
  });
  list.addEventListener("mousemove", (e) => {
    const i = open?.rows.findIndex((r) => r.el.contains(e.target)) ?? -1;
    if (i >= 0 && i !== open.at) mark(i, false);
  });
  // Beside the box and not in the body: what closes itself on a click elsewhere takes this for a part of itself.
  (box.closest(".named") ?? box).after(list);
  list.showPopover();
  open = { box, list, rows: [], at: -1, typed };
  box.setAttribute("aria-expanded", "true");
  box.setAttribute("aria-controls", list.id);
  options.observe(sourceOf(box), { childList: true, subtree: true, characterData: true, attributes: true });
  draw();
  if (open && box.matches("select")) (open.rows[next(1, -1)] ?? open.rows.at(-1)).el.scrollIntoView({ block: "nearest" });
  follow(open);
}
function wait(box, typed) {
  if (box.matches("select") || !sourceOf(box)) return;
  waiting = { box, typed };
  options.observe(sourceOf(box), { childList: true });
}
const options = new MutationObserver((records) => {
  if (waiting && document.activeElement === waiting.box) return show(waiting.box, waiting.typed);
  if (!open || records.every((r) => r.target === open.box && r.type === "attributes")) return; // the box's own
  if (records.some((r) => r.type === "childList") && open.stayed) { open.stayed = false; open.at = -1; }
  draw();
  if (open && open.at < 0 && !open.box.matches("select")) open.list.scrollTop = 0;
});

function close() {
  waiting = null;
  options.disconnect();
  if (!open) return;
  const { box, list } = open;
  open = null;
  list.remove();
  box.classList.remove("above");
  box.setAttribute("aria-expanded", "false");
  for (const name of ["aria-controls", "aria-activedescendant"]) box.removeAttribute(name);
}

let picking = false;
function pick(i) {
  const { box, rows } = open, { option, off } = rows[i];
  if (off) return;
  const stay = !box.matches("select") && option.dataset.stay != null;
  if (stay) Object.assign(open, { typed: false, stayed: true, at: -1 });
  else close();
  if (box.matches("select")) option.selected = true; // not by its value: two may have the same
  else box.value = option.value;
  picking = true;
  try { for (const type of ["input", "change"]) box.dispatchEvent(new Event(type, { bubbles: true })); }
  finally { picking = false; }
  if (stay && open?.box === box) { draw(); if (open) open.list.scrollTop = 0; }
}

// The row a step away from the marked one that can be chosen. With none marked, a <select> starts at what is chosen now.
function next(step, from = open.at) {
  const { box, rows } = open, last = rows.length - 1;
  if (from < 0 && box.matches("select")) {
    const after = rows.findIndex((r) => r.option.index > box.selectedIndex);
    from = after < 0 ? last + 1 : step > 0 ? after - 1 : after; // the last one chosen: none is further down
  } else if (from < 0) from = step > 0 ? -1 : last + 1;
  for (let i = from + step; i >= 0 && i <= last; i += step) if (!rows[i].off) return i;
  return open.at;
}

let word = "", wordAt = 0; // what is being typed on a <select>, to go to
function find(key) {
  const now = performance.now();
  word = now - wordAt < 900 ? word + key.toLowerCase() : key.toLowerCase();
  wordAt = now;
  const { rows, at } = open, start = word.length > 1 ? Math.max(at, 0) : at + 1; // the same letter again: the one after
  for (let n = 0; n < rows.length; n++) {
    const i = (start + n) % rows.length;
    if (!rows[i].off && rows[i].el.textContent.toLowerCase().startsWith(word)) return mark(i);
  }
  if (word.length > 1) { word = ""; find(key); }
}

// ---------- mouse, touch and keyboard ----------
const boxOf = (e) => (e.target instanceof Element && e.target.classList.contains("dropdown") ? e.target : null);
const onChevron = (box, e) => e.clientX > box.getBoundingClientRect().right - 28;

function onDown(e) {
  const box = boxOf(e);
  if (open && open.box !== box && !open.list.contains(e.target)) close();
  if (!box || e.button || box.disabled) return;
  if (!box.matches("select") && !onChevron(box, e)) return; // a click in the text: onClick
  e.preventDefault(); // the browser's own list
  box.focus({ preventScroll: true });
  if (open) close();
  else show(box);
}
function onClick(e) {
  const box = boxOf(e);
  if (box && !box.matches("select") && !open && !onChevron(box, e)) show(box);
}
function onType(e) {
  const box = boxOf(e);
  if (box && !picking && !box.matches("select") && document.activeElement === box) show(box, box.value.trim() !== "");
}
function onKey(e) {
  const box = boxOf(e), select = box?.matches("select");
  if (!box || box.disabled || e.isComposing) return;
  const mine = () => { e.preventDefault(); e.stopPropagation(); };
  const step = { ArrowDown: 1, ArrowUp: -1 }[e.key];
  const typed = select && e.key.length === 1 && !e.ctrlKey && !e.altKey && !e.metaKey && (e.key !== " " || performance.now() - wordAt < 900);
  if (!open) {
    if (e.key === "Enter" || e.key === "Escape") waiting = null; // he is done with it
    if (step || e.key === "F4" || (select && (e.key === "Enter" || e.key === " ")) || typed) {
      if (e.key === "F4" && e.altKey) return; // closes the window
      mine();
      show(box);
      if (open && step && !e.altKey) mark(next(step));
      else if (open && typed) find(e.key);
    }
    return;
  }
  if (step && e.altKey) { mine(); return close(); }
  if (step) { mine(); return mark(next(step)); }
  if (typed) { mine(); return find(e.key); }
  const page = { PageDown: 8, PageUp: -8 }[e.key] ?? (select ? { End: Infinity, Home: -Infinity }[e.key] : null);
  if (page) {
    mine();
    const last = open.rows.length - 1, to = Math.max(0, Math.min(last, Math.max(open.at, 0) + page));
    return mark(open.rows[to].off ? next(to === last ? -1 : 1, to) : to);
  }
  if (e.key === "Enter" && !select && open.at < 0) return close(); // nothing marked: what he typed counts, and Enter goes on to the form
  if (e.key === "Enter" || (select && e.key === " ")) { mine(); return open.at >= 0 ? pick(open.at) : close(); }
  if (e.key === "Escape" || e.key === "F4") { mine(); return close(); }
  if (e.key === "Tab") close();
}

if (!window.hubDropdown) {
  window.hubDropdown = true;
  const sheet = new CSSStyleSheet();
  sheet.replaceSync(CSS);
  document.adoptedStyleSheets.push(sheet);
  new MutationObserver((records) => {
    for (const r of records) {
      if (r.type === "attributes") look(r.target);
      else for (const node of r.addedNodes) look(node);
    }
  }).observe(document, { subtree: true, childList: true, attributes: true, attributeFilter: ["list", "data-name"] });
  look(document.documentElement);
  // In front of the page's own: what a view does with a key or a click elsewhere is not meant for an open list.
  window.addEventListener("mousedown", onDown, true);
  window.addEventListener("click", onClick, true);
  window.addEventListener("input", onType, true);
  window.addEventListener("keydown", onKey, true);
  window.addEventListener("blur", close);
  document.addEventListener("focusout", (e) => { if ((open ?? waiting)?.box === e.target) close(); });
}
