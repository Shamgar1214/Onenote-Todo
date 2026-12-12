import { describe, expect, it } from "vitest";
import { hashTodos, newTodoHtml, parsePage, rewriteTodo } from "../src/parse";

// Shaped like a real OneNote page from GET .../content?includeIDs=true (text made up).
const PAGE = `<html lang="en-US">
	<head>
		<title>Week of Dec 7, 2026</title>
		<meta http-equiv="Content-Type" content="text/html; charset=utf-8" />
	</head>
	<body data-absolute-enabled="true" style="font-family:Calibri;font-size:11pt">
		<div id="div:{a1}{1}" data-id="_default" style="position:absolute;left:48px;top:120px;width:624px">
			<h1 id="h1:{a1}{2}" style="font-size:16pt">Appointments</h1>
			<ul id="ul:{a1}{3}"><li id="li:{a1}{4}">Tue: dentist</li></ul>
			<h1 id="h1:{a1}{5}" style="font-size:16pt">To do</h1>
			<p id="p:{a1}{6}" data-tag="to-do" style="margin-top:5.5pt">Fix the <b>gate</b> latch &amp; hinge</p>
			<p id="p:{a1}{7}" data-tag="to-do:completed" data-id="td-111">Order printer paper</p>
			<p id="p:{a1}{8}" data-tag="important">Not a to-do</p>
			<h2 id="h2:{a1}{9}">Added Dec 5</h2>
			<p id="p:{a1}{10}" data-tag="to-do,important">Pay the water bill</p>
			<ul id="ul:{a1}{11}"><li id="li:{a1}{12}"><span data-tag="to-do">Milk</span></li><li id="li:{a1}{13}"><span data-tag="to-do:completed">Eggs</span></li></ul>
			<!-- InkNode is not supported -->
			<img id="img:{a1}{14}" src="https://graph.microsoft.com/v1.0/x" width="100" />
		</div>
	</body>
</html>`;

describe("parsePage", () => {
	const p = parsePage(PAGE);
	it("reads the title", () => expect(p.title).toBe("Week of Dec 7, 2026"));
	it("finds every to-do, ticked or not, with its heading", () => {
		expect(p.todos.map((t) => [t.text, t.done, t.heading])).toEqual([
			["Fix the gate latch & hinge", false, "To do"],
			["Order printer paper", true, "To do"],
			["Pay the water bill", false, "Added Dec 5"],
			["Milk", false, "Added Dec 5"],
			["Eggs", true, "Added Dec 5"],
		]);
	});
	it("keeps generated ids and our data-ids", () => {
		expect(p.todos[0].genId).toBe("p:{a1}{6}");
		expect(p.todos[1].dataId).toBe("td-111");
		expect(p.todos[3].tag).toBe("li");
	});
	it("lists headings", () => expect(p.headings.map((h) => h.text)).toEqual(["Appointments", "To do", "Added Dec 5"]));
	it("hash changes only when to-dos change", () => {
		const h1 = hashTodos(p);
		expect(hashTodos(parsePage(PAGE.replace("Not a to-do", "Still not")))).toBe(h1);
		expect(hashTodos(parsePage(PAGE.replace('data-tag="to-do" style', 'data-tag="to-do:completed" style')))).not.toBe(h1);
	});
});

describe("rewriteTodo", () => {
	const p = parsePage(PAGE);
	it("ticks a box and keeps formatting and other attributes", () => {
		const out = rewriteTodo(p.todos[0].raw, { done: true, dataId: "td-new" });
		expect(out).toBe('<p data-tag="to-do:completed" style="margin-top:5.5pt" data-id="td-new">Fix the <b>gate</b> latch &amp; hinge</p>');
	});
	it("keeps other note tags when unticking", () => {
		const out = rewriteTodo(p.todos[2].raw, { done: true, dataId: "td-x" });
		expect(out).toContain('data-tag="to-do:completed,important"');
	});
	it("replaces text when it was edited", () => {
		const out = rewriteTodo(p.todos[0].raw, { done: false, dataId: "td-new", text: "Fix the gate <now>" });
		expect(out).toBe('<p data-tag="to-do" style="margin-top:5.5pt" data-id="td-new">Fix the gate &lt;now&gt;</p>');
	});
	it("flips a tag that OneNote pushed onto a span inside a list item", () => {
		const out = rewriteTodo(p.todos[3].raw, { done: true, dataId: "td-milk" });
		expect(out).toBe('<li data-id="td-milk"><span data-tag="to-do:completed">Milk</span></li>');
		expect(parsePage(out).todos[0]).toMatchObject({ text: "Milk", done: true, dataId: "td-milk" });
	});
	it("round-trips through the parser", () => {
		const out = rewriteTodo(p.todos[1].raw, { done: false, dataId: "td-111" });
		expect(parsePage(out).todos[0]).toMatchObject({ text: "Order printer paper", done: false, dataId: "td-111" });
	});
});

describe("newTodoHtml", () => {
	it("escapes text", () => {
		expect(newTodoHtml({ text: 'a < b & "c"', dataId: "td-1" })).toBe('<p data-tag="to-do" data-id="td-1">a &lt; b &amp; &quot;c&quot;</p>');
	});
});
