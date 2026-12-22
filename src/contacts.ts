/**
 * Outlook contacts for the projects planner's Contacts page (its "Import from Outlook"), read-only, through this
 * Worker's Microsoft sign-in. Reached only over the planner's service binding (src/planner-rpc.ts), never over HTTP,
 * and nothing is stored here. Works once Contacts.Read is approved at /auth/login?contacts=1.
 */
import type { Env } from "./env";
import { graph, hasContactsScope } from "./graph";

export interface PlannerContact { name: string; email: string; phone: string; company: string; title: string }

interface GraphContact {
	id: string; displayName?: string | null; givenName?: string | null; surname?: string | null; companyName?: string | null; jobTitle?: string | null;
	emailAddresses?: { address?: string | null }[]; mobilePhone?: string | null; businessPhones?: string[]; homePhones?: string[];
}
const FIELDS = "$select=id,displayName,givenName,surname,companyName,jobTitle,emailAddresses,mobilePhone,businessPhones,homePhones&$top=500";
const MAX = 5000;

export async function contactsStatus(env: Env): Promise<{ granted: boolean; connect_url: string }> {
	return { granted: await hasContactsScope(env), connect_url: `${env.PUBLIC_URL}/auth/login?contacts=1` };
}

class Refused extends Error {}
async function pages<T>(env: Env, path: string, max: number): Promise<T[]> {
	const out: T[] = [];
	let url: string | undefined = path;
	while (url && out.length < max) {
		const r = await graph(env, url);
		if (r.status === 401 || r.status === 403) throw new Refused();
		if (!r.ok) throw new Error(`Reading Outlook contacts failed: ${r.status}`);
		const j = (await r.json()) as { value: T[]; "@odata.nextLink"?: string };
		out.push(...j.value);
		url = j["@odata.nextLink"];
	}
	return out.slice(0, max);
}

function shape(c: GraphContact): PlannerContact {
	const email = c.emailAddresses?.find((e) => e.address)?.address ?? "";
	return {
		name: (c.displayName || [c.givenName, c.surname].filter(Boolean).join(" ") || email).trim(),
		email, phone: c.mobilePhone || c.homePhones?.[0] || c.businessPhones?.[0] || "",
		company: c.companyName ?? "", title: c.jobTitle ?? "",
	};
}

/** The main contacts folder and the folders next to it. granted is false when Microsoft refuses. */
export async function listContacts(env: Env): Promise<{ granted: boolean; contacts: PlannerContact[] }> {
	if (!(await hasContactsScope(env))) return { granted: false, contacts: [] };
	try {
		const all = await pages<GraphContact>(env, `/me/contacts?${FIELDS}`, MAX);
		for (const f of await pages<{ id: string }>(env, "/me/contactFolders?$select=id&$top=20", 20)) {
			if (all.length >= MAX) break;
			all.push(...(await pages<GraphContact>(env, `/me/contactFolders/${encodeURIComponent(f.id)}/contacts?${FIELDS}`, MAX - all.length)));
		}
		const seen = new Set<string>();
		return { granted: true, contacts: all.filter((c) => !seen.has(c.id) && seen.add(c.id)).map(shape).filter((c) => c.name) };
	} catch (e) {
		if (e instanceof Refused) return { granted: false, contacts: [] };
		throw e;
	}
}
