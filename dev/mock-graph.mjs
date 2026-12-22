// Minimal fake of the OneNote bits of Graph, for local end-to-end testing.
import http from 'node:http';
let n = 0;
const state = {
  title: 'Week of Dec 7, 2026',
  modified: '2026-12-07T05:00:00Z',
  body: '<h1>To do</h1><p data-tag="to-do">Call the dentist</p><p data-tag="to-do:completed">Renew <b>parking</b> permit</p><h2>Added Dec 5</h2><p data-tag="to-do">Order filters</p>',
  patches: [],
  todo: {
    lists: [
      { id: 'L1', displayName: 'Tasks', wellknownListName: 'defaultList', isOwner: true, isShared: false },
      { id: 'L2', displayName: 'Flagged email', wellknownListName: 'flaggedEmails', isOwner: true, isShared: false },
      { id: 'L3', displayName: 'Groceries', wellknownListName: 'none', isOwner: true, isShared: true },
    ],
    tasks: {
      L1: [
        { id: 'tA', title: 'Renew registration', status: 'notStarted', importance: 'high', dueDateTime: { dateTime: '2026-12-15T05:00:00.0000000', timeZone: 'UTC' }, isReminderOn: true, reminderDateTime: { dateTime: '2026-12-14T14:00:00.0000000', timeZone: 'UTC' }, body: { content: 'DMV site', contentType: 'text' } },
        { id: 'tB', title: 'Old done thing', status: 'completed', importance: 'normal', completedDateTime: { dateTime: '2026-12-01T00:00:00.0000000', timeZone: 'UTC' }, body: { content: '', contentType: 'text' } },
      ],
      L3: [{ id: 'tC', title: 'Milk', status: 'notStarted', importance: 'normal', body: { content: '', contentType: 'text' } }],
    },
    calls: [],
  },
};
function withIds(html) {
  return html.replace(/<(p|h1|h2|img)((?:(?!(?<![-\w])id=)[^>])*?)(\/?)>/g, (m, t, a, sl) => /\sid="/.test(m) ? m : `<${t} id="${t}:{gen-${++n}}"${a}${sl}>`);
}
function stripIds(html) { return html.replace(/\sid="[^"]*"/g, ''); }
function findEl(html, target) {
  const id = target.replace(/^#/, '');
  const re = new RegExp(`<(p|h1|h2|img)\\b[^>]*(?:\\sid="${id.replace(/[{}]/g, '\\$&')}"|\\sdata-id="${id}")[^>]*?(?:/>|>[\\s\\S]*?</\\1>)`);
  return html.match(re);
}
const srv = http.createServer(async (req, res) => {
  let body = Buffer.alloc(0);
  for await (const c of req) body = Buffer.concat([body, c]);
  const url = new URL(req.url, 'http://x');
  const p = decodeURIComponent(url.pathname);
  const send = (code, obj, type = 'application/json') => { res.writeHead(code, { 'content-type': type }); res.end(typeof obj === 'string' ? obj : JSON.stringify(obj)); };
  if (p === '/_state') return send(200, state);
  if (p === '/_edit' && req.method === 'POST') { const e = JSON.parse(body); Object.assign(state, e); state.modified = new Date().toISOString(); return send(200, state); }
  // ---- Outlook contacts, two pages and one extra folder. A token containing "nocontacts" is refused.
  if (/\/me\/contact(s|Folders)/.test(p)) {
    if ((req.headers.authorization || '').includes('nocontacts')) return send(403, { error: { code: 'ErrorAccessDenied' } });
    if (p.endsWith('/contactFolders')) return send(200, { value: [{ id: 'F1' }] });
    if (p.endsWith('/contactFolders/F1/childFolders')) return send(200, { value: [{ id: 'F2' }] });
    if (p.endsWith('/childFolders')) return send(200, { value: [] });
    if (p.endsWith('/contactFolders/F2/contacts')) return send(200, { value: [{ id: 'c5', displayName: 'Dee Fox', emailAddresses: [] }] });
    if (p.endsWith('/contactFolders/F1/contacts')) return send(200, { value: [{ id: 'c3', displayName: '', givenName: 'Cy', surname: 'Ode', emailAddresses: [], mobilePhone: null, businessPhones: ['555-0103'], homePhones: [] }] });
    if (url.searchParams.get('$skip')) return send(200, { value: [{ id: 'c2', displayName: 'Bo Diaz', emailAddresses: [{ address: 'bo@example.com' }], mobilePhone: null, businessPhones: [], homePhones: ['555-0102'] }, { id: 'c4', displayName: '', emailAddresses: [] }] });
    return send(200, { value: [{ id: 'c1', displayName: 'Ann Lee', emailAddresses: [{ address: 'ann@example.com' }], mobilePhone: '555-0101', businessPhones: ['555-9'], homePhones: [], companyName: 'Acme', jobTitle: 'Pilot' }], '@odata.nextLink': `http://${req.headers.host}/v1.0/me/contacts?$skip=1` });
  }
  // ---- Microsoft To Do (/me/todo). A bearer token containing "notasks" acts like a sign-in without Tasks.ReadWrite.
  if (p.includes('/me/todo/')) {
    if ((req.headers.authorization || '').includes('notasks')) return send(403, { error: { code: 'Forbidden', message: 'Access is denied.' } });
    const td = state.todo;
    if (p.endsWith('/me/todo/lists') && req.method === 'POST') { const b = JSON.parse(body.toString()); const l = { id: 'LP' + (++n), displayName: b.displayName, wellknownListName: 'none', isOwner: true, isShared: false }; td.lists.push(l); return send(201, l); }
    if (p.endsWith('/me/todo/lists')) return send(200, { value: td.lists });
    const m = p.match(/\/me\/todo\/lists\/([^/]+)\/tasks(?:\/([^/]+))?$/);
    if (!m || !td.lists.some((l) => l.id === m[1])) return send(404, { error: { code: 'ResourceNotFound', message: 'not found' } });
    const list = (td.tasks[m[1]] ||= []);
    const b = body.length ? JSON.parse(body.toString()) : {};
    td.calls.push({ method: req.method, path: p, query: url.search, body: b });
    if (!m[2] && req.method === 'GET') {
      const f = url.searchParams.get('$filter') || '';
      const v = list.filter((t) => f === "status ne 'completed'" ? t.status !== 'completed' : f === "status eq 'completed'" ? t.status === 'completed' : true);
      return send(200, { value: v });
    }
    if (!m[2] && req.method === 'POST') { const t = { id: 't' + (++n), status: 'notStarted', importance: 'normal', createdDateTime: new Date().toISOString(), lastModifiedDateTime: new Date().toISOString(), body: { content: '', contentType: 'text' }, ...b }; list.push(t); return send(201, t); }
    const t = list.find((x) => x.id === m[2]);
    if (!t) return send(404, { error: { code: 'ResourceNotFound', message: 'task not found' } });
    if (req.method === 'PATCH') { Object.assign(t, b); for (const k of Object.keys(b)) if (b[k] === null) delete t[k]; if (b.status === 'completed') t.completedDateTime = { dateTime: '2026-12-12T15:30:00.0000000', timeZone: 'UTC' }; return send(200, t); }
    if (req.method === 'DELETE') { list.splice(list.indexOf(t), 1); res.writeHead(204); return res.end(); }
    if (req.method === 'GET') return send(200, t);
  }
  if (p.endsWith('/me/onenote/notebooks')) return send(200, { value: [{ id: 'nb1', displayName: 'My Notebook', lastModifiedDateTime: state.modified }] });
  if (p.endsWith('/notebooks/nb1/sections')) return send(200, { value: [{ id: 's1', displayName: 'Agents', parentNotebook: { displayName: 'My Notebook' } }] });
  if (p.endsWith('/me/onenote/pages')) { const f = url.searchParams.get('$filter') || ''; const q = (f.match(/'(.*)'/) || [])[1] || ''; return send(200, { value: state.title.toLowerCase().includes(q) ? [{ id: 'p1', title: state.title, lastModifiedDateTime: state.modified, parentSection: { displayName: 'Agents' } }] : [] }); }
  if (p.endsWith('/sections/s1/pages') && req.method === 'POST') { state.created = body.toString(); return send(201, { id: 'p2', title: (body.toString().match(/<title>(.*?)<\/title>/) || [])[1], links: { oneNoteWebUrl: { href: 'https://example.invalid/p2' } } }); }
  if (p.endsWith('/me/onenote/sections')) return send(200, { value: [{ id: 's1', displayName: 'Agents', parentNotebook: { displayName: 'My Notebook' } }] });
  if (p.endsWith('/sections/s1/pages')) return send(200, { value: [{ id: 'p1', title: state.title, lastModifiedDateTime: state.modified, links: { oneNoteWebUrl: { href: 'https://example.invalid/p1' } } }] });
  if (p.endsWith('/pages/p1/content') && req.method === 'GET') {
    state.body = withIds(state.body); // ids stay until the next PATCH, like OneNote
    return send(200, `<html><head><title>${state.title}</title></head><body><div id="div:{root}" data-id="_default">${state.body}</div></body></html>`, 'text/html');
  }
  if (p.endsWith('/pages/p1/content') && req.method === 'PATCH') {
    let cmds; const ct = req.headers['content-type'] || '';
    if (ct.includes('multipart')) { const s = body.toString('latin1'); const m = s.match(/name="Commands"[\s\S]*?\r\n\r\n([\s\S]*?)\r\n--/); cmds = JSON.parse(m[1]); }
    else cmds = JSON.parse(body.toString());
    state.patches.push(cmds);
    for (const c of cmds) {
      if (c.target === 'body') { state.body += c.content; continue; }
      if (c.target === 'title') { state.title = c.content; continue; }
      const m = findEl(state.body, c.target);
      if (!m) return send(400, { error: { code: '20117', message: 'target not found ' + c.target } });
      const i = m.index, j = i + m[0].length;
      if (c.action === 'replace') state.body = state.body.slice(0, i) + c.content + state.body.slice(j);
      else if (c.action === 'insert' && c.position === 'before') state.body = state.body.slice(0, i) + c.content + state.body.slice(i);
      else if (c.action === 'insert' || c.action === 'append') state.body = state.body.slice(0, j) + c.content + state.body.slice(j);
    }
    state.body = stripIds(state.body); // generated ids change after an update
    state.modified = new Date().toISOString();
    res.writeHead(204); return res.end();
  }
  send(404, { error: 'mock: no route ' + req.method + ' ' + p });
});
srv.listen(8799, () => console.log('mock graph on 8799'));
