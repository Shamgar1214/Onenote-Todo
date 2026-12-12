/**
 * Parse the HTML that OneNote's API returns for a page (GET /pages/{id}/content?includeIDs=true)
 * into the pieces this app cares about: headings and to-do-tagged paragraphs/list items.
 *
 * OneNote's output HTML is machine-written and well formed, so a small tokenizer is enough and
 * keeps this module pure (testable in Node, no HTMLRewriter needed).
 */

export interface TodoBlock {
	kind: "todo";
	/** Tag name of the element that carries the to-do tag: p, li, h1..h6. */
	tag: string;
	/** OneNote's generated id (needs includeIDs=true). Changes after page updates. */
	genId: string | null;
	/** Our stable id, if the paragraph was written by this app (data-id="td-..."). */
	dataId: string | null;
	text: string;
	done: boolean;
	/** The nearest heading above it on the page ("To do", "Added Dec 5"), or "" if none. */
	heading: string;
	/** The element's full outer HTML as OneNote returned it, used to rewrite it without losing formatting. */
	raw: string;
	/** 0-based order of to-do blocks on the page. */
	index: number;
	/** All note tags on the element (e.g. ["to-do", "important"]). */
	tagged: string[];
}

export interface HeadingBlock {
	kind: "heading";
	level: number;
	text: string;
	genId: string | null;
}

export interface ParsedPage {
	title: string;
	todos: TodoBlock[];
	headings: HeadingBlock[];
}

const VOID = new Set(["br", "img", "meta", "input", "hr", "link", "object", "col", "source", "embed", "wbr", "area", "base", "param", "track"]);
const BLOCKS = new Set(["p", "li", "h1", "h2", "h3", "h4", "h5", "h6"]);
const HEADINGS = new Set(["h1", "h2", "h3", "h4", "h5", "h6"]);

export function decodeEntities(s: string): string {
	return s.replace(/&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos|nbsp|#39);/g, (_m, e: string) => {
		switch (e) {
			case "amp": return "&";
			case "lt": return "<";
			case "gt": return ">";
			case "quot": return '"';
			case "apos": case "#39": return "'";
			case "nbsp": return " ";
		}
		if (e.startsWith("#x")) return String.fromCodePoint(parseInt(e.slice(2), 16));
		return String.fromCodePoint(parseInt(e.slice(1), 10));
	});
}

export function parseAttrs(s: string): Record<string, string> {
	const out: Record<string, string> = {};
	const re = /([a-zA-Z_:][-a-zA-Z0-9_:.]*)\s*(?:=\s*(?:"([^"]*)"|'([^']*)'|([^\s"'>]+)))?/g;
	let m: RegExpExecArray | null;
	while ((m = re.exec(s))) {
		const name = m[1].toLowerCase();
		if (name === "/") continue;
		out[name] = decodeEntities(m[2] ?? m[3] ?? m[4] ?? "");
	}
	return out;
}

/** Split a data-tag value ("to-do:completed, important") into its tags. */
export function splitTags(v: string | undefined): string[] {
	if (!v) return [];
	return v.split(",").map((t) => t.trim()).filter(Boolean);
}

export function todoState(tags: string[]): { isTodo: boolean; done: boolean } {
	const t = tags.find((x) => x === "to-do" || x.startsWith("to-do:"));
	if (!t) return { isTodo: false, done: false };
	return { isTodo: true, done: t === "to-do:completed" };
}

interface Tok {
	type: "open" | "close" | "text";
	name?: string;
	attrs?: Record<string, string>;
	selfClosing?: boolean;
	start: number;
	end: number;
	text?: string;
}

function tokenize(html: string): Tok[] {
	const toks: Tok[] = [];
	const re = /<!--[\s\S]*?-->|<(\/?)([a-zA-Z][a-zA-Z0-9]*)((?:[^>"']|"[^"]*"|'[^']*')*)>/g;
	let last = 0;
	let m: RegExpExecArray | null;
	while ((m = re.exec(html))) {
		if (m.index > last) toks.push({ type: "text", start: last, end: m.index, text: html.slice(last, m.index) });
		last = re.lastIndex;
		if (m[0].startsWith("<!--")) continue;
		const name = m[2].toLowerCase();
		if (m[1]) {
			toks.push({ type: "close", name, start: m.index, end: re.lastIndex });
		} else {
			const attrText = m[3] ?? "";
			const selfClosing = /\/\s*$/.test(attrText) || VOID.has(name);
			toks.push({ type: "open", name, attrs: parseAttrs(attrText.replace(/\/\s*$/, "")), selfClosing, start: m.index, end: re.lastIndex });
		}
	}
	if (last < html.length) toks.push({ type: "text", start: last, end: html.length, text: html.slice(last) });
	return toks;
}

function clean(s: string): string {
	return decodeEntities(s).replace(/\s+/g, " ").trim();
}

/** Find the index of the token that closes the element opened at toks[i]. */
function matchClose(toks: Tok[], i: number): number {
	const name = toks[i].name;
	let depth = 0;
	for (let j = i; j < toks.length; j++) {
		const t = toks[j];
		if (t.type === "open" && t.name === name && !t.selfClosing) depth++;
		else if (t.type === "close" && t.name === name) {
			depth--;
			if (depth === 0) return j;
		}
	}
	return toks.length - 1;
}

export function parsePage(html: string): ParsedPage {
	const toks = tokenize(html);
	const todos: TodoBlock[] = [];
	const headings: HeadingBlock[] = [];
	let title = "";
	let heading = "";
	let i = 0;
	while (i < toks.length) {
		const t = toks[i];
		if (t.type === "open" && t.name === "title" && !t.selfClosing) {
			const j = matchClose(toks, i);
			title = clean(toks.slice(i + 1, j).filter((x) => x.type === "text").map((x) => x.text).join(""));
			i = j + 1;
			continue;
		}
		if (t.type === "open" && t.name && BLOCKS.has(t.name) && !t.selfClosing) {
			const j = matchClose(toks, i);
			// Text of this element, leaving out nested lists (a nested list's items are parsed on their own).
			let text = "";
			let skipDepth = 0;
			let childTags: string[] = [];
			for (let k = i + 1; k < j; k++) {
				const x = toks[k];
				if (x.type === "open" && (x.name === "ul" || x.name === "ol") && !x.selfClosing) skipDepth++;
				else if (x.type === "close" && (x.name === "ul" || x.name === "ol")) skipDepth--;
				else if (skipDepth === 0 && x.type === "text") text += x.text;
				else if (skipDepth === 0 && x.type === "open" && x.name === "span" && childTags.length === 0) {
					// List-level tags come back pushed down onto a span inside each li.
					const st = splitTags(x.attrs?.["data-tag"]);
					if (todoState(st).isTodo) childTags = st;
				}
				else if (skipDepth === 0 && x.type === "open" && x.name === "br") text += " ";
			}
			const own = splitTags(t.attrs?.["data-tag"]);
			const tags = todoState(own).isTodo ? own : childTags;
			const st = todoState(tags);
			const cleanText = clean(text);
			if (st.isTodo) {
				// Only the opening part up to a nested list counts as this block's raw HTML when it holds one.
				todos.push({
					kind: "todo",
					tag: t.name,
					genId: t.attrs?.["id"] || null,
					dataId: t.attrs?.["data-id"] || null,
					text: cleanText,
					done: st.done,
					heading,
					raw: html.slice(t.start, toks[j].end),
					index: todos.length,
					tagged: tags,
				});
			} else if (HEADINGS.has(t.name)) {
				heading = cleanText;
				headings.push({ kind: "heading", level: Number(t.name.slice(1)), text: cleanText, genId: t.attrs?.["id"] || null });
			}
			// Step into li children (nested lists) but past p/h content.
			i = t.name === "li" ? i + 1 : j + 1;
			continue;
		}
		i++;
	}
	return { title, todos, headings };
}

export function escapeHtml(s: string): string {
	return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

/** Rewrite a to-do element's tag string to the given done state, keeping any other tags. */
export function withDone(tags: string[], done: boolean): string {
	let found = false;
	const out = tags.map((t) => {
		if (t === "to-do" || t.startsWith("to-do:")) {
			found = true;
			return done ? "to-do:completed" : "to-do";
		}
		return t;
	});
	if (!found) out.unshift(done ? "to-do:completed" : "to-do");
	return out.join(",");
}

/**
 * Build the replacement HTML for a to-do element from its raw OneNote HTML:
 * - flips the checkbox (on the element, or on the span OneNote pushed it to),
 * - adds our data-id so the item has a stable id from now on,
 * - drops OneNote's generated id (the API discards ids sent in input anyway),
 * - and, only when the text changed, replaces the inner content with plain text.
 */
export function rewriteTodo(raw: string, opts: { done: boolean; dataId: string; text?: string }): string {
	const open = raw.match(/^<([a-zA-Z0-9]+)((?:[^>"']|"[^"]*"|'[^']*')*)>/);
	if (!open) throw new Error("not an element");
	const tag = open[1].toLowerCase();
	const attrs = parseAttrs(open[2]);
	delete attrs["id"];
	attrs["data-id"] = opts.dataId;
	let inner = raw.slice(open[0].length, raw.length - `</${tag}>`.length);
	const ownTags = splitTags(attrs["data-tag"]);
	if (todoState(ownTags).isTodo || opts.text !== undefined) {
		attrs["data-tag"] = withDone(ownTags, opts.done);
		// A tag pushed onto a span would now be doubled; strip it from spans.
		inner = inner.replace(/(<span\b[^>]*?)\sdata-tag="[^"]*"/gi, "$1");
	} else {
		// Tag lives on a child span (list item). Flip it there.
		inner = inner.replace(/(<span\b[^>]*?\sdata-tag=")([^"]*)(")/i, (_m, a: string, v: string, c: string) => a + escapeHtml(withDone(splitTags(decodeEntities(v)), opts.done)) + c);
	}
	inner = inner.replace(/\sid="[^"]*"/g, "");
	if (opts.text !== undefined) {
		// Keep a nested list (li) if there is one; replace only the text before it.
		const nested = inner.search(/<(ul|ol)\b/i);
		inner = escapeHtml(opts.text) + (nested >= 0 ? inner.slice(nested) : "");
	}
	const attrStr = Object.entries(attrs).map(([k, v]) => ` ${k}="${escapeHtml(v)}"`).join("");
	return `<${tag}${attrStr}>${inner}</${tag}>`;
}

/** HTML for a brand-new to-do written by this app. */
export function newTodoHtml(opts: { text: string; dataId: string; done?: boolean }): string {
	return `<p data-tag="${opts.done ? "to-do:completed" : "to-do"}" data-id="${escapeHtml(opts.dataId)}">${escapeHtml(opts.text)}</p>`;
}

/** Cheap stable hash (FNV-1a, hex) used to tell whether a page's to-dos changed. */
export function hashTodos(p: ParsedPage): string {
	const s = p.title + "\u0001" + p.todos.map((t) => `${t.dataId ?? ""}|${t.heading}|${t.done ? 1 : 0}|${t.text}`).join("\u0002");
	let h = 0x811c9dc5;
	for (let i = 0; i < s.length; i++) {
		h ^= s.charCodeAt(i);
		h = Math.imul(h, 0x01000193) >>> 0;
	}
	return h.toString(16).padStart(8, "0");
}
